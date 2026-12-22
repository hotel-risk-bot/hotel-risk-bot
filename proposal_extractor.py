#!/usr/bin/env python3
"""
Hotel Insurance Proposal - Document Extraction & GPT Data Structuring
Extracts text from uploaded PDFs and Excel files, then uses GPT to structure
the data into a standardized format for proposal generation.

Key feature: Smart page-level extraction that identifies quote summary pages
and prioritizes them over forms/endorsements boilerplate.
"""

import os
import json
import sys
import threading
import queue
import time
import logging
import re
import subprocess
import tempfile
from pathlib import Path
from typing import Optional

import openpyxl
from openai import OpenAI
import traceback

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

try:
    from pdf2image import convert_from_path
    HAS_PDF2IMAGE = True
except ImportError:
    HAS_PDF2IMAGE = False

logger = logging.getLogger(__name__)

# OpenAI client (lazy initialization)
_client = None
GPT_MODEL = os.environ.get("OPENAI_MODEL", "gpt-5.6-sol")
MINI_MODEL = os.environ.get("OPENAI_MINI_MODEL", "gpt-5.6-luna")  # fast focused passes
# OCR of image-only quote pages (Nov 4 2026, Harp Hotels / Tower Hill): every page is read at high
# detail by the main model and checked against a second read; see _ocr_page_verified.
OCR_MODEL = os.environ.get("OPENAI_OCR_MODEL", GPT_MODEL)
OCR_CHECK_MODEL = os.environ.get("OPENAI_OCR_CHECK_MODEL", MINI_MODEL)
try:
    OCR_WORKERS = max(1, int(os.environ.get("OCR_WORKERS", "4")))
except ValueError:
    OCR_WORKERS = 4
# A file whose text layer is scrambled (fonts without a character map) is read by OCR like a
# scanned one: its first SCRAMBLED_OCR_MAX_PAGES pages, keeping the best-scored
# SCRAMBLED_OCR_MAX_CHARS characters so the declarations and schedules fit the file's share
# of the model's input. See _page_scrambled (Nov 17 2026).
try:
    SCRAMBLED_OCR_MAX_PAGES = max(1, int(os.environ.get("SCRAMBLED_OCR_MAX_PAGES", "30")))
except ValueError:
    SCRAMBLED_OCR_MAX_PAGES = 30
SCRAMBLED_OCR_MAX_CHARS = 30000


OPENAI_READ_TIMEOUT_SECONDS = 600.0      # 10 min for large extractions
OPENAI_CONNECT_TIMEOUT_SECONDS = 30.0


def _openai_timeout():
    """The client's timeout, built from the OpenAI library's own Timeout class.

    Dec 19 2026: every extraction failed with "Invalid timeout: expected a number, `None`, a
    tuple or `httpx2.Timeout`, got <class 'httpx.Timeout'>". The OpenAI library moved from
    httpx to httpx2 in 2.47.0 (July 2026), and httpx2 2.17.0 (Nov 30 2026) stopped accepting
    the older library's Timeout object. This file built its timeout with `import httpx`, which
    still imports on the server because python-telegram-bot installs it, so the first fresh
    install after Nov 30 handed the client the wrong library's object.

    `openai.Timeout` is whichever class the installed library takes, so it cannot drift again.
    A plain number is the fallback: every version accepts one."""
    return _openai_timeout_for(OPENAI_READ_TIMEOUT_SECONDS)


def _openai_timeout_for(read_seconds):
    """A timeout with `read_seconds` to wait for the reply and the usual 30 seconds to connect."""
    try:
        from openai import Timeout as _OpenAITimeout
        return _OpenAITimeout(float(read_seconds), connect=OPENAI_CONNECT_TIMEOUT_SECONDS)
    except Exception as _t_err:
        logger.warning(f"openai.Timeout unavailable ({_t_err}); using a plain {float(read_seconds):.0f}s timeout")
        return float(read_seconds)


def _get_openai_client():
    """Lazy-initialize the OpenAI client."""
    global _client
    if _client is None:
        api_key = os.environ.get("OPENAI_API_KEY")
        if not api_key:
            raise RuntimeError(
                "OPENAI_API_KEY environment variable not set. "
                "Please add it to your Railway environment variables."
            )
        try:
            _client = OpenAI(api_key=api_key, timeout=_openai_timeout())
        except TypeError as _c_err:
            # The library refused the timeout object: fall back to a plain number so a
            # dependency change can never again stop every extraction at this line.
            logger.warning(f"OpenAI client refused the timeout object ({_c_err}); "
                           f"using a plain {OPENAI_READ_TIMEOUT_SECONDS:.0f}s timeout")
            _client = OpenAI(api_key=api_key, timeout=OPENAI_READ_TIMEOUT_SECONDS)
    return _client


# ---------------------------------------------------------------------------------------------
# Model calls that return JSON: streamed, bounded, and read again when the first read runs out
# ---------------------------------------------------------------------------------------------
# Dec 19 2026, HOS Management (7 quotes, 22 locations, 150,003 characters sent). Three runs:
#   1:19 pm  "GPT response: 0 chars, finish_reason=length" after 8 min 15 s. max_completion_tokens
#            (then 32,000) counts the model's thinking as well as its answer; this submission
#            spent all of it thinking.
#   1:45 pm  with 64,000 tokens and a second read at low effort: no reply within 600 s, then no
#            reply within 1,200 s. The request waited in silence for one finished answer, and an
#            answer that takes much over ten minutes never arrived.
# So every JSON call below is now STREAMED: the answer is received as it is written, which keeps
# the connection alive, lets the page show progress, and lets this code stop a read that is not
# getting anywhere. A read that never starts answering, is cut off, or comes back empty is read
# once more with reasoning_effort "low". A run that worked before sends the same request, plus
# "stream" and a higher ceiling.
#
# gpt-6.1-sol and gpt-6.2-sol: 128,000 max output tokens, effort low/medium(default)/high/xhigh/max.


def _env_number(name, default):
    try:
        return float(os.environ.get(name, "") or default)
    except ValueError:
        return float(default)


# How much quote text the main read is sent. Was 150,000: five of HOS Management's seven quotes
# were cut from the end (one from 49,889 to 27,884 characters), and every multi-quote run in the
# week's log was at the cap. 400,000 characters is 100-160K tokens, under the 272K-token line
# where OpenAI's long-context prices start.
EXTRACT_MAX_INPUT_CHARS = int(_env_number("EXTRACT_MAX_INPUT_CHARS", 400000))
EXTRACT_MAX_COMPLETION_TOKENS = int(_env_number("EXTRACT_MAX_COMPLETION_TOKENS", 100000))
EXTRACT_LEGACY_COMPLETION_TOKENS = 32000        # used only if the model refuses the larger number
# "" = the model's own default. EXTRACT_REASONING_EFFORT=low on Railway reads every submission in
# the faster mode from the start.
EXTRACT_REASONING_EFFORT = (os.environ.get("EXTRACT_REASONING_EFFORT", "") or "").strip().lower()
EXTRACT_RETRY_REASONING_EFFORT = "low"
# "" = standard processing. EXTRACT_SERVICE_TIER=fast on Railway turns on OpenAI's Fast mode
# (faster generation at a higher per-token price) for these calls.
EXTRACT_SERVICE_TIER = (os.environ.get("EXTRACT_SERVICE_TIER", "") or "").strip().lower()

# Seconds. "think" = how long a read may go before the first character of its answer arrives;
# "total" = the whole read. The three good runs on Dec 15 finished in 203-247 s all told.
_MAIN_LIMITS = dict(
    think=_env_number("EXTRACT_THINK_SECONDS", 300),
    total=_env_number("EXTRACT_FIRST_TRY_SECONDS", 900),
    retry_think=_env_number("EXTRACT_RETRY_THINK_SECONDS", 480),
    retry_total=_env_number("EXTRACT_RETRY_SECONDS", 1500),
)
_PASS_LIMITS = dict(
    think=_env_number("PASS_THINK_SECONDS", 150),
    total=_env_number("PASS_TOTAL_SECONDS", 300),
    retry_think=_env_number("PASS_RETRY_THINK_SECONDS", 240),
    retry_total=_env_number("PASS_RETRY_TOTAL_SECONDS", 420),
)
_NOTE_EVERY_SECONDS = 15


class ExtractionReplyError(Exception):
    """A model call gave no usable answer. `problems` holds one phrase per read."""

    def __init__(self, message, problems=None):
        super().__init__(message)
        self.problems = list(problems or [])


class _ReadGaveUp(Exception):
    """One streamed read was stopped by this code. The text is a phrase for the user."""


class _StreamedReply:
    """What a call site reads from a chat completion: choices[0].message.content, choices[0].finish_reason, usage."""

    def __init__(self, text, finish_reason, usage=None, seconds=0.0, first_seconds=None):
        from types import SimpleNamespace as _NS
        self.choices = [_NS(message=_NS(content=text), finish_reason=finish_reason)]
        self.usage = usage
        self.seconds = seconds
        self.first_seconds = first_seconds


def _openai_error(name):
    """An exception class of the installed OpenAI library, or an empty tuple if it has none."""
    try:
        import openai as _lib
        cls = getattr(_lib, name, None)
        return cls if isinstance(cls, type) else ()
    except Exception:
        return ()


def _reply_usage(response):
    """(completion tokens, of which reasoning) from a reply, or (None, None)."""
    try:
        usage = getattr(response, "usage", None)
        total = getattr(usage, "completion_tokens", None)
        details = getattr(usage, "completion_tokens_details", None)
        return total, getattr(details, "reasoning_tokens", None)
    except Exception:
        return None, None


def _minutes(seconds):
    m = max(1, int(round(float(seconds) / 60)))
    return f"{m} minute{'s' if m != 1 else ''}"


def _stream_once(kwargs, think_seconds, total_seconds, note=None):
    """Send one request with stream=True and collect the answer as it arrives.

    The HTTP read runs on its own thread and hands chunks over a queue, so the two limits are
    enforced here whatever the connection is doing: `think_seconds` until the first character of
    the answer, `total_seconds` for the whole read. Raises _ReadGaveUp when a limit passes, and
    the OpenAI library's own error when the request itself fails."""
    chunks, stop, holder = queue.Queue(), threading.Event(), {}

    def _pump():
        stream = None
        try:
            # No bytes for this long ends the read on the HTTP side as well, so an abandoned
            # thread cannot wait forever. No automatic resend: this code decides what to send next.
            client = _get_openai_client().with_options(
                timeout=_openai_timeout_for(max(float(think_seconds), 60.0) + 30.0), max_retries=0)
            stream = client.chat.completions.create(stream=True, stream_options={"include_usage": True}, **kwargs)
            holder["stream"] = stream
            for chunk in stream:
                if stop.is_set():
                    break
                chunks.put(("chunk", chunk))
            chunks.put(("end", None))
        except BaseException as e:      # handed to the reading side, never lost in the thread
            chunks.put(("error", e))
        finally:
            try:
                if stream is not None:
                    stream.close()
            except Exception:
                pass

    threading.Thread(target=_pump, name="openai-stream", daemon=True).start()
    started = time.monotonic()
    parts, n_chars, finish, usage, first_at, last_note = [], 0, None, None, None, started

    def _abandon():
        stop.set()
        try:
            if holder.get("stream") is not None:
                holder["stream"].close()
        except Exception:
            pass

    while True:
        now = time.monotonic()
        elapsed = now - started
        if first_at is None and elapsed > think_seconds:
            _abandon()
            raise _ReadGaveUp(f"spent {_minutes(think_seconds)} thinking without starting its answer")
        if elapsed > total_seconds:
            _abandon()
            raise _ReadGaveUp(f"was still writing after {_minutes(total_seconds)} ({n_chars:,} characters so far)")
        if note and now - last_note >= _NOTE_EVERY_SECONDS:
            last_note = now
            try:
                note(n_chars, elapsed)
            except Exception:
                pass
        limit = (think_seconds if first_at is None else total_seconds) - elapsed
        try:
            kind, item = chunks.get(timeout=max(0.02, min(limit, 2.0, _NOTE_EVERY_SECONDS)))
        except queue.Empty:
            continue
        if kind == "error":
            timeout_err = _openai_error("APITimeoutError")
            if timeout_err and isinstance(item, timeout_err):
                raise _ReadGaveUp(f"went silent for {_minutes(max(float(think_seconds), 60.0) + 30.0)}"
                                  + (f" after {n_chars:,} characters" if n_chars else " without starting its answer"))
            raise item
        if kind == "end":
            break
        chunk_usage = getattr(item, "usage", None)
        if chunk_usage is not None:
            usage = chunk_usage
        for choice in (getattr(item, "choices", None) or []):
            piece = getattr(getattr(choice, "delta", None), "content", None)
            if piece:
                if first_at is None:
                    first_at = time.monotonic()
                parts.append(piece)
                n_chars += len(piece)
            if getattr(choice, "finish_reason", None):
                finish = choice.finish_reason
    return _StreamedReply("".join(parts), finish or "incomplete", usage,
                          seconds=time.monotonic() - started,
                          first_seconds=(first_at - started) if first_at is not None else None)


def _create_with_room(label=None, progress=None, limits=None, **kwargs):
    """Stand-in for `_get_openai_client().chat.completions.create(...)` on a JSON call.

    Streams the answer (see _stream_once). When the read never starts answering, is cut off, or
    comes back empty, it is read once more at low reasoning effort with twice the allowance. A
    model that refuses reasoning_effort, the allowance or the service tier is asked again
    without it; a 429 or 5xx is resent once. Returns an object with the same
    choices[0].message.content / finish_reason / usage a call site already reads. Raises
    ExtractionReplyError when neither read produces a complete answer."""
    if label is None:
        try:
            label = sys._getframe(1).f_code.co_name
        except Exception:
            label = "model call"
    lim = limits or _PASS_LIMITS
    allowance = int(kwargs.get("max_completion_tokens") or EXTRACT_LEGACY_COMPLETION_TOKENS)
    first_effort = (kwargs.get("reasoning_effort") or "").strip().lower()
    if first_effort == EXTRACT_RETRY_REASONING_EFFORT:
        steps = [dict(effort=first_effort, allowance=allowance, think=lim["retry_think"], total=lim["retry_total"])]
    else:
        steps = [dict(effort=first_effort, allowance=allowance, think=lim["think"], total=lim["total"]),
                 dict(effort=EXTRACT_RETRY_REASONING_EFFORT,
                      allowance=min(max(allowance * 2, allowance), max(allowance, EXTRACT_MAX_COMPLETION_TOKENS)),
                      think=lim["retry_think"], total=lim["retry_total"])]

    def _say(msg):
        if progress:
            try:
                progress(msg)
            except Exception:
                pass

    bad_request = _openai_error("BadRequestError")
    transient = tuple(c for c in (_openai_error("RateLimitError"), _openai_error("APIConnectionError"),
                                  _openai_error("InternalServerError")) if c)
    problems = []
    for n, step in enumerate(steps, 1):
        kw = dict(kwargs)
        kw["max_completion_tokens"] = step["allowance"]
        if step["effort"]:
            kw["reasoning_effort"] = step["effort"]
        else:
            kw.pop("reasoning_effort", None)
        if EXTRACT_SERVICE_TIER:
            kw["service_tier"] = EXTRACT_SERVICE_TIER
        lead = ""
        if n > 1:
            lead = "Large submission, second read in a faster mode. "
            _say(f"Large submission: the first read {problems[-1]}. Reading it again in a faster mode "
                 f"(up to {_minutes(step['total'])} more)")

        def _note(chars, elapsed, _lead=lead):
            _say(_lead + (f"The AI is writing its answer: {chars:,} characters so far" if chars
                          else "The AI is reading the quotes"))
            logger.info(f"{label} read {n}: {'writing, ' + format(chars, ',') + ' chars' if chars else 'thinking'} at {elapsed:.0f}s")

        reply, sent, transient_left = None, 0, 1
        while reply is None and sent < 5:
            sent += 1
            logger.info(f"{label} read {n} of {len(steps)}: model={kw.get('model') or 'unset'}, "
                        f"effort={kw.get('reasoning_effort') or 'model default'}, "
                        f"max_completion_tokens={kw['max_completion_tokens']}, "
                        f"answer must start within {step['think']:.0f}s and finish within {step['total']:.0f}s"
                        + (f", service_tier={kw['service_tier']}" if kw.get("service_tier") else ""))
            try:
                reply = _stream_once(kw, step["think"], step["total"], note=_note if progress else None)
            except _ReadGaveUp as gave_up:
                logger.warning(f"{label} read {n}: {gave_up}")
                problems.append(str(gave_up))
                break
            except Exception as e:
                text = str(e)
                refused = bool(bad_request) and isinstance(e, bad_request)
                if refused and "reasoning" in text.lower() and "reasoning_effort" in kw:
                    logger.warning(f"{label} read {n}: model refused reasoning_effort ({text[:200]}); resending without it")
                    kw.pop("reasoning_effort")
                    continue
                if refused and "service_tier" in text and "service_tier" in kw:
                    logger.warning(f"{label} read {n}: model refused service_tier ({text[:200]}); resending without it")
                    kw.pop("service_tier")
                    continue
                if (refused and ("max_completion_tokens" in text or "max_tokens" in text)
                        and kw["max_completion_tokens"] > EXTRACT_LEGACY_COMPLETION_TOKENS):
                    logger.warning(f"{label} read {n}: model refused max_completion_tokens={kw['max_completion_tokens']} "
                                   f"({text[:200]}); resending with {EXTRACT_LEGACY_COMPLETION_TOKENS}")
                    kw["max_completion_tokens"] = EXTRACT_LEGACY_COMPLETION_TOKENS
                    continue
                if transient and isinstance(e, transient) and transient_left:
                    transient_left -= 1
                    logger.warning(f"{label} read {n}: {type(e).__name__} ({text[:200]}); resending once")
                    time.sleep(_env_number("EXTRACT_RESEND_PAUSE_SECONDS", 10))
                    continue
                raise
        if reply is None:
            if len(problems) < n:
                problems.append("could not be sent")
            continue

        text = reply.choices[0].message.content or ""
        finish = reply.choices[0].finish_reason
        used, thinking = _reply_usage(reply)
        logger.info(f"{label} read {n}: {len(text)} chars, finish_reason={finish}, completion_tokens={used}, "
                    f"reasoning_tokens={thinking}, first character at "
                    f"{'-' if reply.first_seconds is None else format(reply.first_seconds, '.0f') + 's'}, done at {reply.seconds:.0f}s")
        if finish == "stop" and text.strip():
            return reply
        if finish == "length":
            problems.append(f"used its whole {kw['max_completion_tokens']:,}-token allowance thinking and wrote nothing"
                            if not text.strip() else
                            f"ran out of its {kw['max_completion_tokens']:,}-token allowance part-way through the answer")
        elif finish == "incomplete":
            problems.append(f"lost its connection after {len(text):,} characters")
        elif not text.strip():
            problems.append(f"came back empty (finish_reason={finish})")
        else:
            problems.append(f"stopped early (finish_reason={finish})")

    raise ExtractionReplyError(f"{label}: " + "; ".join(f"read {i}: {p}" for i, p in enumerate(problems, 1)), problems)


def _main_extraction_reply(messages, what="", progress=None):
    """The main extraction request. Returns (text, finish_reason); raises ExtractionReplyError
    worded for the person at the screen when neither read produces a complete answer."""
    kwargs = dict(model=GPT_MODEL, messages=messages, response_format={"type": "json_object"},
                  max_completion_tokens=EXTRACT_MAX_COMPLETION_TOKENS)
    if EXTRACT_REASONING_EFFORT:
        kwargs["reasoning_effort"] = EXTRACT_REASONING_EFFORT
    try:
        reply = _create_with_room(label="Main extraction", progress=progress, limits=_MAIN_LIMITS, **kwargs)
    except ExtractionReplyError as e:
        detail = "; ".join(f"read {i}: {p}" for i, p in enumerate(e.problems, 1)) or str(e)
        raise ExtractionReplyError(
            "The AI could not finish reading this submission" + (f" ({what})" if what else "") + ". "
            + detail[:1].upper() + detail[1:] + ". Nothing was extracted. Click Extract & Analyze to try again.",
            e.problems)
    return reply.choices[0].message.content, reply.choices[0].finish_reason


# Keywords that indicate a page contains important quote data (high priority)
QUOTE_PAGE_KEYWORDS = [
    "QUOTATION", "QUOTE", "PROPOSAL", "INDICATION",
    "COVERAGE -", "COVERAGE -", "COVERAGE:", "COVERAGE SUMMARY",
    "PREMIUM BREAKDOWN", "PREMIUM SUMMARY", "TOTAL PREMIUM",
    "Total Cost of Policy", "Total General Liability Premium",
    "Total Property Premium", "Total Umbrella Premium",
    "LIMITS OF INSURANCE", "LIMITS OF LIABILITY",
    "GENERAL LIABILITY LIMITS", "PROPERTY LIMITS",
    "DEDUCTIBLE", "DEDUCTIBLES",
    "SCHEDULE OF LOCATIONS", "SCHEDULE OF VALUES",
    "INSURED INFORMATION", "NAMED INSURED",
    "EFFECTIVE DATE", "EXPIRATION DATE",
    "AGENCY INFORMATION", "BROKER",
    "PREMIUM:", "RATE:", "EXPOSURE:",
    "DECLARATIONS", "DECLARATION PAGE",
    "COMMERCIAL GENERAL LIABILITY DECLARATIONS",
    "COMMERCIAL PROPERTY DECLARATIONS",
    "WORKERS COMPENSATION DECLARATIONS",
    "COMMERCIAL AUTO DECLARATIONS",
    "UMBRELLA DECLARATIONS",
    "PREMIUM BREAKDOWN",
    "SCHEDULE OF FORMS",
    "SUBJECTIVITIES", "SUBJECTIVES",
    "CONDITIONS & SUBJECTIVES", "CONDITIONS AND SUBJECTIVES",
    "BINDING CONDITIONS", "BINDING REQUIREMENTS",
    "BINDING SUBJECTIVITIES",
    "CLASS CODE", "CLASSIFICATION",
    "OPTIONAL COVERAGES",
    "ADDITIONAL COVERAGES",
    "SUBLIMITS",
    "SUBLIMITS OF LIABILITY",
    "EXTENSIONS OF COVERAGE",
    "COVERAGE EXTENSIONS",
    "FORMS SCHEDULE",
    "ENDORSEMENT SCHEDULE",
    "FORMS AND ENDORSEMENTS",
    "UNDERLYING INSURANCE",
    "TOWER STRUCTURE",
    "RATING BASIS",
    "PAYROLL",
    "INSURING CLAUSE",
    "INSURING AGREEMENT",
    "EMPLOYEE THEFT",
    "FORGERY OR ALTERATION",
    "SOCIAL ENGINEERING",
    "COMPUTER AND FUNDS TRANSFER",
    "FIDELITY",
    "CRIME COVERAGE",
    "FOREFRONT",
]

# Keywords that indicate boilerplate forms/endorsements (low priority)
BOILERPLATE_KEYWORDS = [
    "THIS ENDORSEMENT CHANGES THE POLICY",
    "PLEASE READ IT CAREFULLY",
    "THIS ENDORSEMENT MODIFIES INSURANCE",
    "COMMON POLICY CONDITIONS",
    "COMMERCIAL GENERAL LIABILITY COVERAGE FORM",
    "COMMERCIAL PROPERTY CONDITIONS",
    "COMMERCIAL PROPERTY COVERAGE FORM",
    "CAUSES OF LOSS",
    "TERRORISM RISK INSURANCE ACT",
    "NUCLEAR HAZARD EXCLUSION",
    "EXCLUSION OF TERRORISM",
    "POLICYHOLDER DISCLOSURE",
    "NOTICE OF TERRORISM",
    "Section 102(1) of the Act",
    "means activities against persons",
    "intimidate or coerce a government",
    "Â© Insurance Services Office",
    "Â© ISO Properties",
    "Includes copyrighted material",
]


_CRITICAL_PAGE_PATTERNS = (
    re.compile(r"LIMITS?\s+OF\s+LIABILITY\s*:\s*(?:USD|US\$|\$)\s*\d"),
    re.compile(r"RETROACTIVE\s+DATE\s*:\s*(?:\d{1,2}[/ ]|[A-Z]+\s+\d{1,2},?\s+\d{4})"),
    # Beazley quote letters (Dec 22 2026, Cherry Hospitality / Deadly Weapons Protection): every
    # page of the quote itself is headed "Beazley | <product> | Quote | Page N". The page naming the
    # insurer and named insured scored -1 and the "Endorsements Effective at Inception" list -4, so
    # both fell outside the text while 40 pages of specimen policy wording stayed in.
    re.compile(r"\|\s*QUOTE\s*\|\s*PAGE\s+\d+"),
    re.compile(r"ENDORSEMENTS\s+EFFECTIVE\s+AT\s+INCEPTION"),
)


def _score_page(page_text: str) -> float:
    """
    Score a PDF page based on how likely it contains important quote data.
    Higher score = more important.
    """
    text_upper = page_text.upper()
    score = 0.0

    # CRITICAL PAGES: These must ALWAYS be included - give maximum boost
    # These are schedule pages that contain essential structured data
    _critical_page_keywords = [
        "ADDITIONAL NAMED INSURED",
        "SCHEDULE OF LOCATIONS",
        "SCHEDULE OF CLASSES",
        "SCHEDULE OF VALUES",
        "SCHEDULE OF HAZARDS",
        "PREMIUM DETAIL",
        "PREMIUM BREAKDOWN",
        "TOTAL COST OF POLICY",
        "TOTAL POLICY COST",
        "COST SUMMARY",
        "COST BREAK OUT BY LOCATION",
        "PREMIUM AND FEES",
        "SCHEDULE OF UNDERLYING",
        "DESIGNATED PREMISES",
        "PREMISES AND BUILDINGS",
        "LOCATION 1",
        "LOCATION 2",
        "LOCATION 3",
        "BLDG#",
        "BUILDING DESCRIPTION",
        "ADDITIONAL COVERAGES INCLUDED",
        "POLICY COVERAGES",
        "CONTINUITY DATE",
        "PRIOR AND PENDING",
        "EXTENDED REPORTING PERIOD",
        "FORMS AND ENDORSEMENTS ATTACHED",
        "ATTACH AND FORM PART",
        "EXCESS LIABILITY POLICY",
        "ATTACHING EXCESS",
        "UNDERLYING LIMITS",
        "UNDERLYING INSURANCE",
        "ATTACHMENT POINT",
        "FOLLOWING FORM",
        "EXCESS OF $",
        "EXCESS LIABILITY QUOTATION",
        "LIMITS OF LIABILITY",
        "WARRANTS",
        "POLICY ATTACHMENTS",
    ]
    is_critical = False
    for kw in _critical_page_keywords:
        if kw in text_upper:
            score += 50.0  # Massive boost - these pages are NEVER dropped
            is_critical = True
            break
    # Schedule lines with an amount or a date (Oct 20 2026): a declarations / endorsement
    # schedule such as the AEGIS Terror Shield "General Liability Extension" page
    # ("3. Limit of Liability:  USD 2,000,000 each and every Claim", "6. Retroactive Date:
    # 30 October 2026") scored 6 and fell outside the text the model saw (Vista Lodging).
    if not is_critical:
        for _rx in _CRITICAL_PAGE_PATTERNS:
            if _rx.search(text_upper):
                score += 50.0
                is_critical = True
                break

    # Positive signals: quote/summary content
    for keyword in QUOTE_PAGE_KEYWORDS:
        if keyword.upper() in text_upper:
            score += 2.0

    # Strong positive: contains dollar amounts with commas (premium figures)
    dollar_amounts = re.findall(r'\$\s*[\d,]+(?:\.\d{2})?', page_text)
    if dollar_amounts:
        score += min(len(dollar_amounts) * 0.5, 5.0)

    # Strong positive: contains percentage rates
    rates = re.findall(r'\d+\.\d{2,4}\s*%?', page_text)
    if rates:
        score += min(len(rates) * 0.3, 3.0)

    # Detect if this is a forms SCHEDULE/LIST page (lists form numbers + descriptions)
    # These pages are HIGH VALUE - they list the forms attached to the policy
    # Do NOT penalize them with boilerplate keywords
    is_forms_schedule = any(kw in text_upper for kw in [
        "FORMS SCHEDULE", "ENDORSEMENT SCHEDULE", "FORMS AND ENDORSEMENTS",
        "SCHEDULE OF FORMS", "FORMS & EXCLUSIONS APPLICABLE",
        "FORMS APPLICABLE", "ENDORSEMENTS APPLICABLE",
        "POLICY FORMS AND ENDORSEMENTS",
    ])
    # Also detect if page has many form numbers (e.g., CP 00 10, CG 00 01, etc.)
    form_numbers = re.findall(r'[A-Z]{2,4}\s*\d{2,4}\s+\d{2,4}', page_text)
    # Also detect NASC/NXLL style form numbers (e.g., NASC 0002 08 09, NXLL 110)
    nasc_forms = re.findall(r'(?:NASC|NXLL|CSXC|CSIP)\s*\d{3,4}', page_text)
    all_form_count = len(form_numbers) + len(nasc_forms)
    # A page of forms-schedule rows is critical whatever its heading (Nov 30 2026, RR Bensalem /
    # Kinsale GL): the list ran onto a second page with no heading of its own, and its hyphenated
    # numbers ("CAS3173-1220 - Exclusion - Human Trafficking") matched neither pattern above, so
    # the page scored near zero, fell outside the text the model saw, and the proposal listed 34
    # of 53 forms with the Human Trafficking exclusion among the 19 left off.
    if not is_critical:
        try:
            from forms_schedule_audit import count_schedule_rows
            _sched_rows = count_schedule_rows(page_text)
        except Exception:
            _sched_rows = 0
        if _sched_rows >= 5:
            score += 50.0
            is_critical = True
            is_forms_schedule = True
    if all_form_count >= 3:
        is_forms_schedule = True
        score += 10.0  # High boost for pages with form numbers - these are critical
    elif all_form_count >= 1:
        score += 3.0  # Moderate boost for pages with at least one form number

    # Negative signals: boilerplate forms (but NOT forms schedule pages or critical pages)
    if not is_forms_schedule and not is_critical:
        for keyword in BOILERPLATE_KEYWORDS:
            if keyword.upper() in text_upper:
                score -= 3.0

    # Negative: very long pages with mostly prose (forms text)
    # But NOT forms schedule pages or critical pages which are tabular
    if not is_forms_schedule and not is_critical and len(page_text) > 3000 and score < 2:
        # Check if it's mostly prose (few numbers, lots of text)
        num_count = len(re.findall(r'\d+', page_text))
        word_count = len(page_text.split())
        if word_count > 0 and num_count / word_count < 0.05:
            score -= 2.0

    return score


# Common English and insurance words: a page of real text, a schedule or a list of names
# carries plenty of them; a page drawn with fonts that have no character map does not.
_READABLE_VOCAB = frozenset("""
the of and to in for is on or by with this that be as are any not policy insurance coverage insured
liability shall which from at your you we our form forms date premium limit limits each total page schedule
part endorsement endorsements number name address city state zip county location locations building
buildings value values property general commercial occurrence aggregate damage injury bodily personal
advertising medical products completed operations rented premises exclusion exclusions conditions
declarations effective expiration period company insurer named additional deductible retention fee fees
tax taxes surplus lines amount payment rate rating basis class classification exposure sales hotel hotels
motel inn suites terrorism notice cancellation will may must has have been other all such its their under
per than more less only also within after before during against including include includes provided
provide following above below if no yes see attached included excluded business income extra expense
contents equipment breakdown flood earthquake wind hail storm named windstorm replacement cost actual cash
valuation coinsurance agreed sublimit sublimits claim claims made description title line interline liquor
umbrella excess underlying quote quotation proposal subject
""".split())


def _page_scrambled(text: str) -> bool:
    """True when a page's extracted text is junk: a text layer drawn with fonts that carry no
    character map (Burlington GL policy, Nov 17 2026: "8295 30 5 3 012 542 21 295 30043").
    Readable words are under 3% of its characters and common words under 5 per 1,000. A list of
    proper names (HotelBound's county list, 13% words) or a schedule of figures with its column
    labels passes; a nearly empty page is never called scrambled."""
    nonspace = sum(1 for c in text or "" if not c.isspace())
    if nonspace < 200:
        return False
    words = re.findall(r"[A-Za-z]{3,}", text)
    hits = sum(1 for w in words if w.lower() in _READABLE_VOCAB)
    return len(words) < 0.03 * nonspace and hits * 1000 < 5 * nonspace


_PAGE_SPLIT_RE = re.compile(r"(?m)(?=^--- Page \d+)")


def _trim_page_margins(text):
    """Remove each page's shared left margin and any trailing spaces.

    pdftotext -layout indents a whole page by its left margin (64 spaces a line on a Progressive
    quote). The margin carries nothing, so it goes; spacing inside a line is not touched, so
    every column still lines up with the rows above and below it."""
    if not isinstance(text, str) or not text:
        return text
    out = []
    for page in _PAGE_SPLIT_RE.split(text):
        lines = page.split("\n")
        ind = sorted(len(ln) - len(ln.lstrip(" ")) for ln in lines
                     if ln.strip() and not ln.startswith("--- Page"))
        # the indent nine lines in ten share, so one flush-left line does not cancel the trim
        cut = ind[len(ind) // 10] if ind else 0
        out.append("\n".join(
            ln.rstrip() if ln.startswith("--- Page")
            else ln[min(cut, len(ln) - len(ln.lstrip(" "))):].rstrip() for ln in lines))
    return "".join(out)


def extract_text_from_pdf_smart(pdf_path: str, max_chars: int = 100000) -> str:
    """
    Smart PDF text extraction that prioritizes quote summary pages
    over forms/endorsements boilerplate.

    Extracts text page-by-page, scores each page, and returns the
    highest-scoring pages up to max_chars.
    """
    try:
        # Get total page count
        result = subprocess.run(
            ["pdfinfo", pdf_path],
            capture_output=True, text=True, timeout=30
        )
        pages_match = re.search(r"Pages:\s+(\d+)", result.stdout)
        total_pages = int(pages_match.group(1)) if pages_match else 0

        if total_pages == 0:
            logger.warning(f"pdfinfo returned 0 pages, falling back to pdfplumber")
            return _extract_with_pdfplumber(pdf_path, max_chars)
        
        # Log file size for debugging
        file_size = os.path.getsize(pdf_path)
        logger.info(f"PDF file size: {file_size} bytes")

        logger.info(f"PDF has {total_pages} pages, extracting page-by-page for scoring")

        # Extract text page by page
        page_texts = []
        for page_num in range(1, total_pages + 1):
            result = subprocess.run(
                ["pdftotext", "-layout", "-f", str(page_num), "-l", str(page_num), pdf_path, "-"],
                capture_output=True, text=True, timeout=30
            )
            if result.returncode == 0:
                page_text = result.stdout.strip()
                if page_text:
                    score = _score_page(page_text)
                    page_texts.append({
                        "page": page_num,
                        "text": page_text,
                        "score": score,
                        "chars": len(page_text)
                    })

        # --- Scrambled text layer (Nov 17 2026, WS Management / Hampton Tulare Burlington GL) ---
        # A Vertafore "ABCpdf" policy draws its text with Type 3 fonts that carry no character map,
        # so pdftotext returns digits and symbols on every page ("8295 30 5 3 012 542 21 295"). The
        # model saw junk (only one Arial box with the premium was readable) and the forms audit then
        # matched the policy to another file's forms. When most pages read like that, the file is read
        # like a scanned one: its first pages by OCR, scored and selected as usual.
        _scrambled_read = False
        if page_texts and HAS_PDF2IMAGE:
            _scr = [p["page"] for p in page_texts if _page_scrambled(p["text"])]
            if len(_scr) >= max(3, 0.5 * len(page_texts)):
                _n_ocr = min(total_pages, SCRAMBLED_OCR_MAX_PAGES)
                logger.warning(f"Scrambled text layer: {len(_scr)} of {len(page_texts)} text pages of "
                               f"{os.path.basename(pdf_path)} are unreadable; reading pages 1-{_n_ocr} by OCR")
                try:
                    _res = _ocr_pages(pdf_path, list(range(1, _n_ocr + 1)))
                    _ocr_pt = []
                    for pg in range(1, _n_ocr + 1):
                        _t = (_res.get(pg) or ("", "", ""))[0]
                        if _t and len(_t.strip()) > 50:
                            _ocr_pt.append({"page": pg, "text": _t, "score": _score_page(_t), "chars": len(_t)})
                    if _ocr_pt:
                        page_texts = _ocr_pt
                        max_chars = min(max_chars, SCRAMBLED_OCR_MAX_CHARS)
                        _scrambled_read = True
                        _rest = (f"; pages {_n_ocr + 1}-{total_pages} were not read" if total_pages > _n_ocr else "")
                        _OCR_REVIEW_NOTES.setdefault(_ocr_note_key(pdf_path), []).append(
                            ("scrambled", f"pages 1-{_n_ocr} of {total_pages} were read by OCR{_rest}"))
                except Exception as e:
                    logger.error(f"Scrambled-text OCR failed: {e}")

        # --- OCR fallback for image-only pages AND thin-critical pages ---
        # Thin-critical: < 500 chars of pdftotext but mentions a tabular keyword
        # (e.g. Tower Hill PREMISES AND BUILDINGS where headers extract but the Bldg# table is image-based)
        if page_texts and HAS_PDF2IMAGE and not _scrambled_read:
            text_pages_map = {p["page"]: p for p in page_texts}
            missing_pages = [p for p in range(1, total_pages + 1) if p not in text_pages_map]
            _thin_crit_kw = (
                "PREMISES AND BUILDINGS", "SCHEDULE OF LOCATIONS", "SCHEDULE OF VALUES",
                "BLDG#", "BUILDING DESCRIPTION", "BUILDING LIMIT", "TOTAL INSURED VALUE",
                "COVERAGE BY LOCATION", "DESIGNATED PREMISES", "LOCATION SCHEDULE",
                "ADDITIONAL COVERAGES INCLUDED", "POLICY COVERAGES",
            )
            thin_pages = []
            for _p in page_texts:
                if _p["chars"] < 500:
                    _up = _p["text"].upper()
                    if any(kw in _up for kw in _thin_crit_kw):
                        thin_pages.append(_p["page"])
            ocr_targets = sorted(set(missing_pages + thin_pages))
            if ocr_targets and len(ocr_targets) <= 10:
                logger.info(f"OCR: {len(missing_pages)} image-only + {len(thin_pages)} thin-critical pages = {ocr_targets}")
                try:
                    # Verified high-detail reads, in parallel (see _ocr_page_verified, Nov 4 2026)
                    _ocr_res = _ocr_pages(pdf_path, ocr_targets)
                    for pg in ocr_targets:
                        ocr_text = (_ocr_res.get(pg) or ("", "", ""))[0]
                        if ocr_text and len(ocr_text) > 50:
                            if pg in text_pages_map:
                                _ent = text_pages_map[pg]
                                _merged = _ent["text"] + "\n" + ocr_text
                                _ent["text"] = _merged
                                _ent["chars"] = len(_merged)
                                _ent["score"] = _score_page(_merged) + 20
                                logger.info(f"OCR (thin) page {pg}: merged to {len(_merged)} chars, score={_ent['score']}")
                            else:
                                score = _score_page(ocr_text)
                                page_texts.append({
                                    "page": pg,
                                    "text": ocr_text,
                                    "score": score + 20,
                                    "chars": len(ocr_text)
                                })
                                logger.info(f"OCR page {pg}: {len(ocr_text)} chars, score={score + 20}")
                except Exception as e:
                    logger.error(f"OCR fallback setup failed: {e}")

        if not page_texts:
            logger.warning("No text extracted from any pages via pdftotext, trying pdfplumber fallback")
            return _extract_with_pdfplumber(pdf_path, max_chars)

        # Sort by score (highest first), then by page number for ties
        page_texts.sort(key=lambda x: (-x["score"], x["page"]))

        # Log the top and bottom scored pages
        logger.info(f"Page scoring results ({len(page_texts)} pages with text):")
        for p in page_texts[:10]:
            logger.info(f"  Page {p['page']}: score={p['score']:.1f}, chars={p['chars']}")
        if len(page_texts) > 10:
            logger.info(f"  ... {len(page_texts) - 10} more pages")
            for p in page_texts[-3:]:
                logger.info(f"  Page {p['page']}: score={p['score']:.1f}, chars={p['chars']} (lowest)")

        # Select pages up to max_chars, prioritizing high-score pages
        selected_pages = []
        total_chars = 0
        for p in page_texts:
            if total_chars + p["chars"] > max_chars:
                # If we haven't selected any pages yet, take at least the first one
                if not selected_pages:
                    selected_pages.append(p)
                break
            selected_pages.append(p)
            total_chars += p["chars"]

        # Re-sort selected pages by page number for coherent reading order
        selected_pages.sort(key=lambda x: x["page"])

        logger.info(
            f"Selected {len(selected_pages)} of {len(page_texts)} pages "
            f"({total_chars} chars) for GPT extraction"
        )

        # Combine selected pages with page markers
        parts = []
        for p in selected_pages:
            parts.append(f"\n--- Page {p['page']} ---\n{p['text']}")

        return "\n".join(parts)

    except Exception as e:
        logger.error(f"Smart PDF extraction failed, falling back to pdfplumber: {e}")
        return _extract_with_pdfplumber(pdf_path, max_chars)


# ─── OCR of image-only pages ─────────────────────────────────────────────────
# Why (Nov 4 2026, Harp Hotels Inc / Tower Hill quote QT0000152418, a 13-page "Microsoft: Print To
# PDF" file with no text layer): the old full-file OCR sent every page in one call at OpenAI's
# "low" image detail (each page squeezed to 512 px), so the model guessed the digits. The Premises
# and Buildings page (Building $7,250,000, BPP $300,000, Business Income $400,000) came back as
# $1,250,000 / $50,000 / $412,000 on one run and a $2,170,000 TIV on another.
# Now each page is rendered at 200 DPI and read at high detail by the main model (OCR_MODEL), a
# second model reads it in parallel (OCR_CHECK_MODEL) and the dollar amounts / percentages of the
# two reads are compared. When they differ the page is read again by the main model at 300 DPI and
# the read the re-read agrees with wins; if nothing agrees a REVIEW REQUIRED note goes to the
# review screen (_OCR_REVIEW_NOTES, attached in structure_insurance_data).

_OCR_REVIEW_NOTES = {}   # cleaned file name -> [notes]

_OCR_SYSTEM = ("You are a meticulous OCR engine for insurance documents. You transcribe exactly what is "
               "printed on the page and nothing else.")
_OCR_INSTRUCTION = (
    "Transcribe every piece of text on this page exactly as printed. Copy every number, date, percentage "
    "and dollar amount character for character: never round, estimate, correct or recalculate a figure. "
    "Keep each table or schedule row on one line, the label first and its value(s) after it, in the printed "
    "order. Do not summarize, explain or add anything. If a character cannot be read, write [illegible] in "
    "its place.")
# A percentage may follow dot leaders ("Coinsurance ......90% or 100%"); only a digit + point
# before it (the tail of "1.5%") rules it out.
_OCR_FIGURE_RE = re.compile(r"\$\s?\d[\d,]*(?:\.\d+)?|(?<!\w)(?<!\d\.)\d+(?:\.\d+)?\s?%")


def _ocr_note_key(pdf_path: str) -> str:
    """The file name the rest of the pipeline knows (uploads are saved as '<8 hex>_<name>')."""
    return re.sub(r"^[0-9a-f]{8}_", "", os.path.basename(str(pdf_path or "")))


def _render_page_b64(pdf_path: str, page: int, dpi: int) -> str:
    """One PDF page as a base64 grayscale PNG (rendered one page at a time to keep memory low)."""
    import base64
    from io import BytesIO
    imgs = convert_from_path(pdf_path, dpi=dpi, first_page=page, last_page=page)
    if not imgs:
        return ""
    buf = BytesIO()
    imgs[0].convert("L").save(buf, format="PNG", optimize=True)
    return base64.b64encode(buf.getvalue()).decode()


def _ocr_image(img_b64: str, model: str) -> str:
    """Transcribe one page image at high detail."""
    kwargs = dict(
        model=model,
        messages=[
            {"role": "system", "content": _OCR_SYSTEM},
            {"role": "user", "content": [
                {"type": "text", "text": _OCR_INSTRUCTION},
                {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{img_b64}", "detail": "high"}},
            ]},
        ],
        max_completion_tokens=12000,
    )
    try:
        resp = _get_openai_client().chat.completions.create(reasoning_effort="low", **kwargs)
    except Exception as e:  # a model without reasoning controls
        if "reasoning" not in str(e).lower():
            raise
        resp = _get_openai_client().chat.completions.create(**kwargs)
    return (resp.choices[0].message.content or "").strip()


def _ocr_figures(text: str) -> list:
    """Dollar amounts and percentages in a read, normalised, as a sorted multiset."""
    out = []
    for m in _OCR_FIGURE_RE.findall(text or ""):
        v = re.sub(r"[\s$,]", "", m)
        if re.search(r"\.0+$", v) and not v.endswith("%"):
            v = re.sub(r"\.0+$", "", v)
        out.append(v)
    return sorted(out)


def _ocr_show(v: str) -> str:
    """A normalised figure back in display form: '7250000' -> '$7,250,000'."""
    if v.endswith("%"):
        return v
    try:
        whole, _, dec = v.partition(".")
        return "$" + f"{int(whole):,}" + (("." + dec) if dec else "")
    except ValueError:
        return v


def _ocr_page_verified(pdf_path: str, page: int) -> tuple:
    """Read one page twice (main + check model) and reconcile.
    Returns (text, note, level): level "" (figures agree), "info" (two reads differed and a third
    read settled it) or "review" (could not be confirmed)."""
    from concurrent.futures import ThreadPoolExecutor
    b64 = _render_page_b64(pdf_path, page, 200)
    if not b64:
        return "", "", ""
    with ThreadPoolExecutor(max_workers=2) as ex:
        fa = ex.submit(_ocr_image, b64, OCR_MODEL)
        fb = ex.submit(_ocr_image, b64, OCR_CHECK_MODEL) if OCR_CHECK_MODEL and OCR_CHECK_MODEL != OCR_MODEL else None
        try:
            a = fa.result()
        except Exception as e:
            logger.error(f"OCR page {page}: main read failed: {e}")
            a = None
        b = None
        if fb is not None:
            try:
                b = fb.result()
            except Exception as e:
                logger.warning(f"OCR page {page}: check read failed: {e}")
    if a is None and b is None:
        return "", f"page {page} could not be read", "review"
    if a is None:
        return b, f"page {page} was read only once (the main read failed), so its figures are unconfirmed", "review"
    if b is None:
        return a, "", ""
    set_a, set_b = set(_ocr_figures(a)), set(_ocr_figures(b))
    if set_a == set_b:          # same figures (one read listing a repeated figure once more is not a misread)
        return a, "", ""
    only_a, only_b = sorted(set_a - set_b), sorted(set_b - set_a)
    logger.warning(f"OCR page {page}: reads disagree ({only_a[:4]} vs {only_b[:4]}); re-reading at 300 DPI")
    try:
        c = _ocr_image(_render_page_b64(pdf_path, page, 300), OCR_MODEL)
    except Exception as e:
        logger.error(f"OCR page {page}: re-read failed: {e}")
        c = None

    def _show(vals):
        return ", ".join(_ocr_show(v) for v in vals[:6])
    new_c = []
    if c is not None:
        # The third read settles the figures the two reads disagree on, provided it brings no new
        # figure of its own (a third version of a number means the page is not reliable).
        set_c = set(_ocr_figures(c))
        new_c = sorted(set_c - set_a - set_b)
        a_ok = not new_c and set(only_a) <= set_c and not (set(only_b) & set_c)
        b_ok = not new_c and set(only_b) <= set_c and not (set(only_a) & set_c)
        if not (only_a and only_b):
            # One read only left figures out (a skipped row): nothing was misread, nothing to report.
            if only_a and a_ok:
                return a, "", ""
            if only_b and b_ok:
                return c, "", ""
        elif a_ok:
            return a, (f"page {page}: two reads differed ({_show(only_a)} vs {_show(only_b)}); a third read "
                       f"confirmed {_show(only_a)}"), "info"
        elif b_ok:
            return c, (f"page {page}: two reads differed ({_show(only_a)} vs {_show(only_b)}); a third read "
                       f"confirmed {_show(only_b)}"), "info"
    detail = "; ".join(x for x in (("one read: " + _show(only_a)) if only_a else "",
                                   ("other read: " + _show(only_b)) if only_b else "",
                                   ("third read: " + _show(new_c)) if new_c else "") if x)
    # Text used: the sharper 300 DPI read when it gave its own version of a figure, else the main read.
    return (c if new_c else a), f"page {page}: the figures could not be confirmed by two reads ({detail})", "review"


def _ocr_pages(pdf_path: str, pages: list) -> dict:
    """{page: (text, note, level)} for the given pages, read in parallel. Notes are kept in
    _OCR_REVIEW_NOTES under the file's name for structure_insurance_data."""
    from concurrent.futures import ThreadPoolExecutor
    results = {}
    if not pages:
        return results
    with ThreadPoolExecutor(max_workers=min(OCR_WORKERS, len(pages))) as ex:
        futs = {ex.submit(_ocr_page_verified, pdf_path, p): p for p in pages}
        for f, p in futs.items():
            try:
                results[p] = f.result()
            except Exception as e:
                logger.error(f"OCR page {p} failed: {e}")
                results[p] = ("", f"page {p} could not be read", "review")
    notes = [(lvl, n) for _p, (_t, n, lvl) in sorted(results.items()) if n]
    if notes:
        _OCR_REVIEW_NOTES.setdefault(_ocr_note_key(pdf_path), []).extend(notes)
    return results


def _extract_with_ocr(pdf_path: str, total_pages: int = 0, max_pages: int = 20) -> str:
    """OCR for image-only PDFs (no text layer at all, e.g. Tower Hill "Microsoft: Print To PDF"
    quotes): every page up to max_pages, read and verified one page at a time (see above)."""
    if not HAS_PDF2IMAGE:
        logger.warning("pdf2image not available, cannot perform OCR")
        return ""
    try:
        if total_pages <= 0:
            try:
                _pi = subprocess.run(["pdfinfo", pdf_path], capture_output=True, text=True, timeout=30)
                _pm = re.search(r"Pages:\s+(\d+)", _pi.stdout or "")
                total_pages = int(_pm.group(1)) if _pm else 0
            except Exception:
                total_pages = 0
        n = min(total_pages, max_pages) if total_pages > 0 else max_pages
        logger.info(f"OCR: reading {n} page(s) of {os.path.basename(pdf_path)} at high detail "
                    f"({OCR_MODEL}, checked by {OCR_CHECK_MODEL})")
        results = _ocr_pages(pdf_path, list(range(1, n + 1)))
        parts = [f"\n--- Page {p} ---\n{t}" for p, (t, _n, _l) in sorted(results.items()) if t]
        text = "\n".join(parts)
        logger.info(f"OCR: extracted {len(text)} chars from {len(parts)} page(s)")
        return text
    except Exception as e:
        logger.error(f"OCR extraction failed: {e}")
        return ""


def _extract_with_pdfplumber(pdf_path: str, max_chars: int = 120000) -> str:
    """Fallback PDF extraction using pdfplumber (pure Python, no system deps)."""
    if not HAS_PDFPLUMBER:
        logger.warning("pdfplumber not available, falling back to basic pdftotext")
        return extract_text_from_pdf(pdf_path)
    
    try:
        logger.info(f"Using pdfplumber for extraction: {pdf_path}")
        file_size = os.path.getsize(pdf_path)
        logger.info(f"PDF file size: {file_size} bytes")
        
        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            logger.info(f"pdfplumber: PDF has {total_pages} pages")
            
            # Extract and score pages
            page_texts = []
            for i, page in enumerate(pdf.pages):
                try:
                    text = page.extract_text() or ""
                    if text.strip():
                        score = _score_page(text)
                        page_texts.append({
                            "page": i + 1,
                            "text": text,
                            "score": score,
                            "chars": len(text)
                        })
                except Exception as e:
                    logger.warning(f"pdfplumber: error on page {i+1}: {e}")
                    continue
            
            if not page_texts:
                logger.warning("pdfplumber: No text extracted from any pages, trying OCR fallback")
                return _extract_with_ocr(pdf_path, total_pages)
            
            logger.info(f"pdfplumber: extracted text from {len(page_texts)} of {total_pages} pages")
            
            # Sort by score (highest first)
            page_texts.sort(key=lambda x: (-x["score"], x["page"]))
            
            # Log top scored pages
            for p in page_texts[:10]:
                logger.info(f"  Page {p['page']}: score={p['score']:.1f}, chars={p['chars']}")
            
            # Select pages up to max_chars
            selected_pages = []
            total_chars = 0
            for p in page_texts:
                if total_chars + p["chars"] > max_chars:
                    if not selected_pages:
                        selected_pages.append(p)
                    break
                selected_pages.append(p)
                total_chars += p["chars"]
            
            # Re-sort by page number
            selected_pages.sort(key=lambda x: x["page"])
            
            logger.info(f"pdfplumber: selected {len(selected_pages)} pages ({total_chars} chars)")
            
            parts = []
            for p in selected_pages:
                parts.append(f"\n--- Page {p['page']} ---\n{p['text']}")
            
            return "\n".join(parts)
    
    except Exception as e:
        logger.error(f"pdfplumber extraction failed: {e}")
        return extract_text_from_pdf(pdf_path)


def extract_text_from_pdf(pdf_path: str) -> str:
    """Extract text from a PDF file using pdftotext (basic full extraction)."""
    try:
        result = subprocess.run(
            ["pdftotext", "-layout", pdf_path, "-"],
            capture_output=True, text=True, timeout=60
        )
        if result.returncode == 0 and result.stdout.strip():
            logger.info(f"Extracted {len(result.stdout)} chars from PDF: {pdf_path}")
            return result.stdout
        else:
            # Fallback: try without layout flag
            result = subprocess.run(
                ["pdftotext", pdf_path, "-"],
                capture_output=True, text=True, timeout=60
            )
            if result.returncode == 0:
                logger.info(f"Extracted {len(result.stdout)} chars from PDF (no layout): {pdf_path}")
                return result.stdout
            logger.error(f"pdftotext failed: {result.stderr}")
            return ""
    except Exception as e:
        logger.error(f"PDF extraction error: {e}")
        return ""


def extract_text_from_excel(excel_path: str) -> str:
    """Extract data from an Excel file (SOV or schedule)."""
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        all_text = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            all_text.append(f"\n=== Sheet: {sheet_name} ===\n")
            for row in ws.iter_rows(values_only=True):
                cells = [str(c) if c is not None else "" for c in row]
                if any(c.strip() for c in cells):
                    all_text.append(" | ".join(cells))
        text = "\n".join(all_text)
        logger.info(f"Extracted {len(text)} chars from Excel: {excel_path}")
        return text
    except Exception as e:
        logger.error(f"Excel extraction error: {e}")
        return ""


def extract_document(file_path: str) -> str:
    """Extract text from a document based on its file extension."""
    ext = Path(file_path).suffix.lower()
    if ext == ".pdf":
        return extract_text_from_pdf(file_path)
    elif ext in (".xlsx", ".xls"):
        return extract_text_from_excel(file_path)
    else:
        logger.warning(f"Unsupported file type: {ext}")
        return ""


def extract_document_smart(file_path: str) -> str:
    """Extract text from a document using smart extraction for PDFs."""
    ext = Path(file_path).suffix.lower()
    if ext == ".pdf":
        return extract_text_from_pdf_smart(file_path)
    elif ext in (".xlsx", ".xls"):
        return extract_text_from_excel(file_path)
    else:
        logger.warning(f"Unsupported file type: {ext}")
        return ""


def _parse_hotelbound_costs(combined_text: str) -> dict:
    """
    Deterministic parser for HotelBound / RT Specialty property quotes.

    HotelBound quotes contain TWO different "totals":
      - RT cover "Cost Summary" → Total Policy Cost (all-in incl. SLT, stamp, EMPA, carrier policy fee)
      - Lloyd's "Quotation Memorandum" → PREMIUM AND FEES Total (Lloyd's-side: premium + brokerage + assoc)

    The RT cover Total Policy Cost is the number the insured actually pays. GPT often grabs the
    Lloyd's memo total instead, so this parser scans the raw text directly and returns authoritative
    values that override GPT for HotelBound/RT Specialty quotes.

    Returns:
        {
            "detected": bool,                        # True if HotelBound markers present
            "base_premium": float,                   # Property Premium / Non-Admitted Premium
            "total_policy_cost": float,              # RT cover Total Policy Cost (all-in)
            "fl_surplus_lines_tax": float,
            "fl_stamp_fee": float,
            "empa_surcharge": float,
            "carrier_policy_fee": float,
            "lloyd_memo_total": float,               # Quotation Memorandum total (for reference)
            "tiv": float,                            # TIV from RISK DETAILS section
            "account_corp": str,                     # Corporate entity from ACCOUNT NAME line
            "account_dba": str,                      # DBA / hotel brand from ACCOUNT NAME line
            "locations": [                            # Per-location Cost Break Out (if multi-location)
                {"lid": str, "street": str, "city": str, "state": str, "zip": str,
                 "county": str, "agg_premium": float, "premium": float, "fee": float,
                 "bldg_value": float, "bpp_value": float, "bi_value": float, "tiv": float}
            ]
        }
    """
    result = {
        "detected": False,
        "base_premium": 0.0,
        "total_policy_cost": 0.0,
        "fl_surplus_lines_tax": 0.0,
        "fl_stamp_fee": 0.0,
        "empa_surcharge": 0.0,
        "carrier_policy_fee": 0.0,
        "lloyd_memo_total": 0.0,
        "tiv": 0.0,
        "account_corp": "",
        "account_dba": "",
        "locations": [],
    }
    if not combined_text:
        return result

    text_upper = combined_text.upper()
    # Marker detection: must have at least one HotelBound/RT marker AND a Cost Summary or Quotation Memorandum
    markers = ("HOTELBOUND", "RT SPECIALTY", "RYAN TURNER SPECIALTY", "RYAN SPECIALTY", "OWNERS FIRST ASSOCIATION")
    has_marker = any(m in text_upper for m in markers)
    has_structure = ("COST SUMMARY" in text_upper) or ("QUOTATION MEMORANDUM" in text_upper)
    if not (has_marker and has_structure):
        return result
    result["detected"] = True

    def _to_num(s):
        try:
            return float(str(s).replace(",", "").replace("$", "").strip())
        except (ValueError, TypeError, AttributeError):
            return 0.0

    # --- Cost Summary line-item patterns (RT cover, page 2) ---
    _money = r"\$?\s*([\d,]+(?:\.\d{1,2})?)"
    _patterns = {
        "base_premium": [
            rf"Property\s+Premium\s+{_money}",
            rf"Non[-\s]?Admitted\s+Premium\s*:?\s*{_money}",
        ],
        "fl_surplus_lines_tax": [
            rf"FL\s+Surplus\s+Lines?\s+Tax\s+{_money}",
            rf"Surplus\s+Lines?\s+Tax\s*:?\s*{_money}",
        ],
        "fl_stamp_fee": [
            rf"FL\s+Stamp\s+Fee\s+{_money}",
            rf"Stamp\s+Fee\s*:?\s*{_money}",
            rf"FSLSO\s+Service\s+Fee\s*:?\s*{_money}",
        ],
        "empa_surcharge": [
            rf"Florida\s+Non[-\s]?Residential\s+Surcharge\s+{_money}",
            rf"EMPA\s+Surcharge\s*:?\s*{_money}",
        ],
        "carrier_policy_fee": [
            rf"Carrier\s+Policy\s+Fee\s+{_money}",
            rf"Other\s+Policy\s+Fees\s*:?\s*{_money}",
        ],
        "total_policy_cost": [
            rf"Total\s+Policy\s+Cost\s+{_money}",
        ],
        "lloyd_memo_total": [
            # PREMIUM AND FEES block: "Total: $84,795"
            rf"PREMIUM\s+AND\s+FEES[\s\S]{{0,1200}}?Total\s*:?\s*{_money}",
        ],
    }
    for field, pats in _patterns.items():
        for pat in pats:
            m = re.search(pat, combined_text, re.IGNORECASE)
            if m:
                val = _to_num(m.group(1))
                if val > 0:
                    result[field] = val
                    break

    # Sanity check: Total Policy Cost should be >= base premium. If not, drop it.
    if 0 < result["total_policy_cost"] < result["base_premium"]:
        logger.warning(
            f"HotelBound parser: Total Policy Cost ({result['total_policy_cost']}) < base premium "
            f"({result['base_premium']}) — likely mis-parse, discarding."
        )
        result["total_policy_cost"] = 0.0

    # --- ACCOUNT NAME line parse (Quotation Memorandum cover + Cost Break Out pages) ---
    # Format: "ACCOUNT NAME: RCA Blvd Hotel LLC dba Hampton Inn Palm Beach Gardens"
    # Also handles "INSURED: RCA Blvd Hotel LLC dba Hampton Inn Palm Beach Gardens and any subsidiary..."
    _acct_patterns = [
        r"ACCOUNT\s+NAME\s*:?\s*(.+?)(?:\r?\n|CONTROL\s*#|$)",
        r"INSURED\s*:?\s*(.+?)(?:\s+and\s+any\s+subsidiary|\r?\n|MAILING\s+ADDRESS|$)",
        r"Applicant\s*:?\s*(.+?)(?:\r?\n|RCA|\d{4}\s+\w)",
    ]
    for pat in _acct_patterns:
        m = re.search(pat, combined_text, re.IGNORECASE | re.DOTALL)
        if not m:
            continue
        raw = m.group(1).strip()
        dba_split = re.split(r"\s+dba\s+|\s+d/b/a\s+", raw, maxsplit=1, flags=re.IGNORECASE)
        if len(dba_split) == 2:
            corp, dba = dba_split[0].strip(), dba_split[1].strip()
            dba = re.split(r"\s+and\s+any\s+subsidiary|\s+CONTROL\s*#", dba, maxsplit=1, flags=re.IGNORECASE)[0].strip()
            if corp and not result["account_corp"]:
                result["account_corp"] = corp
            if dba and not result["account_dba"]:
                result["account_dba"] = dba
        else:
            if not result["account_corp"]:
                result["account_corp"] = raw
        if result["account_corp"] and result["account_dba"]:
            break

    # --- TIV from RISK DETAILS section (Quotation Memorandum) ---
    m_tiv = re.search(r"\bTIV\s*:?\s*\$?\s*([\d,]+(?:\.\d{1,2})?)", combined_text, re.IGNORECASE)
    if m_tiv:
        result["tiv"] = _to_num(m_tiv.group(1))

    # --- Cost Break Out By Location (multi-location HotelBound quotes) ---
    # Section header followed by per-location rows. Each row: LID Street City State Zip County
    # AggPrem Premium Fee Bldg BPP BI TIV
    _cb_section_match = re.search(
        r"Cost\s+Break\s+Out\s+By\s+Location([\s\S]{0,15000})",
        combined_text, re.IGNORECASE,
    )
    if _cb_section_match:
        section = _cb_section_match.group(1)
        # HotelBound Cost Break Out rows are column-aligned via pdftotext -layout. Each column is
        # separated by 2+ spaces; tokens within a column (e.g. "Palm Beach Gardens") are single-spaced.
        # Anchor by State (2 caps) + Zip (5 digits) which uniquely identifies the column join, then
        # split forward/backward by 2+ space boundaries.
        row_re = re.compile(
            r"(?P<lid>\d{10,15})\s{2,}"
            r"(?P<rest>.+?)\s{2,}"
            r"(?P<state>[A-Z]{2})\s+(?P<zip>\d{5})\s{2,}"
            r"(?P<county>[A-Za-z .'-]+?)\s{2,}"
            r"\$?(?P<agg>[\d,]+(?:\.\d{1,2})?)\s{2,}"
            r"\$?(?P<prem>[\d,]+(?:\.\d{1,2})?)\s{2,}"
            r"\$?(?P<fee>[\d,]+(?:\.\d{1,2})?)\s{2,}"
            r"\$?(?P<bldg>[\d,]+(?:\.\d{1,2})?)\s{2,}"
            r"\$?(?P<bpp>[\d,]+(?:\.\d{1,2})?)\s{2,}"
            r"\$?(?P<bi>[\d,]+(?:\.\d{1,2})?)\s{2,}"
            r"\$?(?P<tiv>[\d,]+(?:\.\d{1,2})?)"
        )
        for m in row_re.finditer(section):
            # Split "rest" (Street + City) by last 2+ space gap: street | city
            rest = m.group("rest").strip()
            _sc = re.split(r"\s{2,}", rest, maxsplit=1)
            if len(_sc) == 2:
                street, city = _sc[0].strip(), _sc[1].strip()
            else:
                # Fallback: single-spaced — split on transition from digit-led street to
                # all-cap-initial city words.
                street, city = rest, ""
            result["locations"].append({
                "lid": m.group("lid"),
                "street": street,
                "city": city,
                "state": m.group("state"),
                "zip": m.group("zip"),
                "county": m.group("county").strip(),
                "agg_premium": _to_num(m.group("agg")),
                "premium": _to_num(m.group("prem")),
                "fee": _to_num(m.group("fee")),
                "bldg_value": _to_num(m.group("bldg")),
                "bpp_value": _to_num(m.group("bpp")),
                "bi_value": _to_num(m.group("bi")),
                "tiv": _to_num(m.group("tiv")),
            })

    logger.info(
        f"HotelBound parser: detected={result['detected']}, base_premium={result['base_premium']}, "
        f"total_policy_cost={result['total_policy_cost']}, lloyd_memo_total={result['lloyd_memo_total']}, "
        f"locations={len(result['locations'])}"
    )
    return result


def _run_hotelbound_pass(data: dict, items: list, combined_text: str = "") -> bool:
    """
    Full deterministic HotelBound quote pass (hotelbound_quote.py). Picks the untruncated text
    of the HotelBound quote file out of `items` ([{filename, text}]) — the fair-budget
    combined_text can cut the back of a 35-page quote where the Schedule of Values, Cost Break
    Out and Shared Limits disclosure live — parses it, and writes the result over the property
    coverage (premium/fees, subjectivities, terrorism, applicable deductibles, earned-premium
    disclosure, per-building schedule, shared-limits figures).

    Returns True when a HotelBound quote was detected and applied.
    """
    try:
        from hotelbound_quote import parse_hotelbound_quote, apply_hotelbound_to_data, find_hotelbound_text
    except Exception as _imp_err:
        logger.warning(f"hotelbound_quote module unavailable: {_imp_err}")
        return False
    text = find_hotelbound_text(items) or ""
    if not text and combined_text and "HOTELBOUND" in combined_text.upper():
        text = combined_text
        items = [{"filename": "combined", "text": combined_text}]
    if not text:
        return False
    hb = parse_hotelbound_quote(text)
    if not hb.get("detected"):
        return False
    # items let the pass find the HotelBound quote's own entry when there are several property
    # policies (WS Management, Nov 16 2026), instead of writing over whatever is in "property"
    apply_hotelbound_to_data(data, hb, items)
    logger.info("HotelBound pass: property section now sourced from the HotelBound quote")
    return True


def _apply_hotelbound_overrides(data: dict, hb: dict) -> None:
    """
    Apply HotelBound parser output to the extracted `data` dict, overriding the GPT-extracted
    property coverage and locations with the authoritative values from _parse_hotelbound_costs.

    Mutates `data` in place. No-op when hb["detected"] is False.
    """
    if not hb or not hb.get("detected"):
        return

    coverages = data.setdefault("coverages", {})
    prop = coverages.get("property")
    if not isinstance(prop, dict):
        return

    base_premium = hb.get("base_premium", 0.0)
    total_policy_cost = hb.get("total_policy_cost", 0.0)

    # Only override when we have credible numbers.
    if base_premium > 0:
        old_prem = prop.get("premium")
        prop["premium"] = base_premium
        logger.info(f"HotelBound override: property.premium {old_prem} -> {base_premium}")

    if total_policy_cost > 0:
        old_total = prop.get("total_premium")
        prop["total_premium"] = total_policy_cost
        logger.info(f"HotelBound override: property.total_premium {old_total} -> {total_policy_cost}")
        if base_premium > 0:
            prop["taxes_fees"] = round(total_policy_cost - base_premium, 2)
            logger.info(f"HotelBound override: property.taxes_fees -> {prop['taxes_fees']}")

    # Itemized taxes/fees breakdown — store for downstream proposal generation visibility.
    breakdown = {}
    for k in ("fl_surplus_lines_tax", "fl_stamp_fee", "empa_surcharge", "carrier_policy_fee"):
        v = hb.get(k, 0.0)
        if v > 0:
            breakdown[k] = v
    if breakdown:
        prop["taxes_fees_breakdown"] = breakdown

    # Property-level TIV from RISK DETAILS (or computed from per-location values below)
    hb_tiv = hb.get("tiv", 0.0)

    # Multi-location: populate coverage_by_location and top-level locations[] from the
    # Cost Break Out By Location table.
    hb_locs = hb.get("locations") or []
    if hb_locs:
        cbl = []
        for loc in hb_locs:
            cbl.append({
                "premise": len(cbl) + 1,
                "building": 1,
                "lid": loc["lid"],
                "address": f"{loc['street']}, {loc['city']}, {loc['state']} {loc['zip']}",
                "building_value": loc["bldg_value"],
                "bpp_value": loc["bpp_value"],
                "business_income": loc["bi_value"],
                "tiv": loc["tiv"],
                "premium": loc["premium"],
                "fee": loc["fee"],
                "agg_premium": loc["agg_premium"],
            })
        prop["coverage_by_location"] = cbl
        logger.info(f"HotelBound override: property.coverage_by_location set with {len(cbl)} locations")

        # Sum per-location TIV as a fallback if RISK DETAILS TIV wasn't found
        if hb_tiv <= 0:
            hb_tiv = sum(l.get("tiv", 0.0) for l in hb_locs)

    # Set property.tiv so Schedule of Locations / Coverage Summary can render the right number
    if hb_tiv > 0:
        prop["tiv"] = hb_tiv

    # Override property.limits for HotelBound — the SOV table's Bldg Value / BPP Value / BI Value
    # are insured values (TIV components), NOT coverage limits. The only real limit on a HotelBound
    # Quotation Memorandum is the "Overall Program Limit of Liability any one Occurrence" from the
    # RISK DETAILS section. GPT frequently inflates BPP/Building/BI limits to the TIV amount and
    # produces a misleading limits breakdown. Replace with the single program limit.
    if hb_tiv > 0:
        _hb_limits = [
            {"description": "Overall Program Limit of Liability any one Occurrence",
             "limit": f"${hb_tiv:,.0f}"},
            {"description": "Business Income", "limit": "Actual Loss Sustained"},
        ]
        _old_limits = prop.get("limits") or []
        prop["limits"] = _hb_limits
        logger.info(
            f"HotelBound override: property.limits replaced ({len(_old_limits)} entries) -> "
            f"Overall Program Limit ${hb_tiv:,.0f}"
        )

    # Populate top-level locations[] from HotelBound data so Schedule of Locations renders
    # the correct DBA + TIV. Apply for BOTH single- and multi-location HotelBound quotes —
    # GPT routinely populates locations[0].name with the ATC occupancy description ("Hotel/Motel")
    # instead of the DBA, and locations[0].tiv with 0.
    account_corp = (hb.get("account_corp") or "").strip()
    account_dba = (hb.get("account_dba") or "").strip()

    if hb_locs:
        rebuilt = []
        for i, loc in enumerate(hb_locs):
            _name = account_dba if account_dba else ""
            rebuilt.append({
                "number": str(i + 1),
                "name": _name,
                "corporate_entity": account_corp,
                "dba": account_dba,
                "address": loc["street"],
                "city": loc["city"],
                "state": loc["state"],
                "zip": loc["zip"],
                "description": "Hotel/Motel",
                "tiv": loc["tiv"],
            })
        data["locations"] = rebuilt
        logger.info(f"HotelBound override: locations[] rebuilt with {len(rebuilt)} entries (corp={account_corp!r}, dba={account_dba!r})")
    else:
        existing = data.get("locations") or []
        if existing:
            first = existing[0] if isinstance(existing[0], dict) else {}
            _curr_name = (first.get("name") or "").strip()
            if account_dba and (not _curr_name or _curr_name.lower() in ("hotel/motel", "hotel", "motel", "hotel or motel", "pending", "")):
                first["name"] = account_dba
            if account_corp and not (first.get("corporate_entity") or "").strip():
                first["corporate_entity"] = account_corp
            if account_dba and not (first.get("dba") or "").strip():
                first["dba"] = account_dba
            if hb_tiv > 0 and (not first.get("tiv") or first.get("tiv") == 0):
                first["tiv"] = hb_tiv
            existing[0] = first
            data["locations"] = existing
            logger.info(f"HotelBound override: locations[0] patched (name={first.get('name')!r}, tiv={first.get('tiv')!r})")

    ci = data.setdefault("client_info", {})
    if isinstance(ci, dict):
        if account_corp and not (ci.get("named_insured") or "").strip():
            ci["named_insured"] = account_corp
        if account_dba and not (ci.get("dba") or "").strip():
            ci["dba"] = account_dba

    # Strip Berkley / GL / EPLI / Auto / Liquor / Umbrella forms that bled into property
    _existing_forms = prop.get("forms_endorsements") or []
    if isinstance(_existing_forms, list) and _existing_forms:
        cleaned = _clean_property_forms_endorsements(_existing_forms)
        if len(cleaned) != len(_existing_forms):
            logger.info(
                f"HotelBound override: property.forms_endorsements cleaned "
                f"{len(_existing_forms)} -> {len(cleaned)} (stripped GL/EPLI/Berkley prefixes)"
            )
            prop["forms_endorsements"] = cleaned


# Form-number prefixes that should NEVER appear in a PROPERTY quote's forms_endorsements.
# Covers: ISO General Liability (CG…), Berkley Specialty liability endorsements (BR…),
# Berkley jacket / common-policy forms (EMN/EMJ/EMD/EMO/EGD/EMC), ISO Industry Liability
# common-policy forms used on GL (IL…), AmTrust/AD/AI/DE/JA/NASC/NXLL/GLF/CLOC, Auto (CA),
# Liquor (LL), package add-ons (EPL/CYB/WPA), Berkley TRIA notice ("EN P5"), umbrella
# prefixes (CSXC/EXL/HS XS/FUT/XS/CX). Matches both compact ("CG0001") and spaced
# ("CG 00 01") form-number formats.
_NONPROPERTY_FORM_PREFIXES = (
    # ISO General Liability — compact and spaced
    "CG ", "CG0", "CG1", "CG2", "CG3", "CG4", "CG5", "CG7", "CG9",
    # ISO Industry Liability common-policy forms (Common Policy Conditions, Nuclear Energy
    # Exclusion, etc.) — these appear on GL quotes alongside CG forms.
    "IL ", "IL0", "IL1", "IL2", "IL9",
    # Berkley liability endorsements
    "BR ", "BR-", "BR0", "BR1", "BR2", "BR3", "BR4", "BR5", "BR6", "BR7", "BR8", "BR9",
    "BR013", "BR014", "BR902",
    # Berkley jackets / Common Policy / Schedule of Forms (always liability-side)
    "EMN", "EMJ", "EMD", "EMO", "EGD", "EMC",
    # Berkley TRIA / acceptance notices
    "EN P5", "ENP5", "EN  P5",
    "POLICYHOLDER NOTICE", "POLICYHOLDER  NOTICE",
    # AmTrust / AD / AI / DE / JA / NASC / NXLL / GLF / generic GL / CLOC
    "AD ", "AI ", "DE ", "JA ", "NXLL", "NASC", "GLF", "GL ",
    "CLOC",
    # Auto
    "CA ", "CA-",
    # Liquor
    "LL ", "LL-", "LL FLIQL",
    # GL packages / Cyber / EPL / WC
    "EPL", "CYB", "WPA", "EP1", "FLSL", "SSIC", "FUT-SS", "FUT SS", "GL STATE",
    # Umbrella / Excess
    "CSXC", "EXL ", "HS XS", "FUT ", "XS ", "CX ",
    # Ascot Specialty GL — CGA/CGC/CGL series (e.g. CGA 418 Human Trafficking
    # Exclusion, CGA HOS E0xx hospitality exclusions, CGC 004 OFAC, CGA DEC)
    # and Ascot admin/notice forms that ride the GL quote
    "CGA", "CGC", "CGL",
    "ASIC INT", "INT N0", "INT CN",
    # AmTrust complimentary cyber package that rides GL quotes (CY99xx policy /
    # endorsements, CYDEC dec page, MKT marketing sheets, ILSIG signature dec,
    # PN99 policyholder notices)
    "CY99", "CYDEC", "MKT", "ILSIG", "PN99",
    # Patch AC: Travelers EPLI / claims-made liability forms (LIA-7139 ERP
    # options, AFE-19038 premium disclosure, NTC-19068 contact notice, ACF)
    # bled into property when an EPLI file shared the submission
    "LIA-", "AFE-", "ACF-", "NTC-",
)


# Form-number prefixes that should NEVER appear in an UMBRELLA / EXCESS quote's
# forms_endorsements. Covers all property + all GL/EPLI/Liquor/Auto/Cyber prefixes. Anything
# not on this reject list is allowed through — umbrella carriers use varied form numbering
# (HS XS, EXL, FUT, NMA, LMA, NUF, NXLL, CSXC, CX, SCU, "Schedule of Underlying", etc.) so
# the safer approach is to blacklist GL/property forms rather than whitelist a small set.
_NONUMBRELLA_FORM_PREFIXES = (
    # Property — ISO + Tower Hill/Vantage Risk + HotelBound jacket
    "CP ", "CPF", "CFP", "TC ", "VR ", "EC ", "EB-", "EB0",
    # NOTE (Sep 15 2026, Neptune Lodging E&O near-miss): a bare "HSIC" prefix here
    # stripped EVERY Houston Specialty excess form (HSIC CX ES 01 44 Assault or
    # Battery, HSIC CX ES 01 35 Total Firearms, HSIC CX ES 01 80 Sublimits/Reduced
    # Limits in Underlying, ...). Only the property-jacket HSIC forms are listed now,
    # and _is_umbrella_native_form_number() below overrides every prefix on this list.
    "MS PR", "MS DEC", "MS EBC", "HSIC SP", "HSIC SOS", "HSIC PR", "HSIC CP", "MS GEN",
    "HB ",
    # ISO General Liability — compact and spaced
    "CG ", "CG0", "CG1", "CG2", "CG3", "CG4", "CG5", "CG7", "CG9",
    # ISO Industry Liability common-policy
    "IL ", "IL0", "IL1", "IL2", "IL9",
    # Berkley liability + jacket + TRIA
    "BR ", "BR-", "BR0", "BR1", "BR2", "BR3", "BR4", "BR5", "BR6", "BR7", "BR8", "BR9",
    "BR013", "BR014", "BR902",
    "EMN", "EMJ", "EMD", "EMO", "EGD", "EMC",
    "EN P5", "ENP5", "EN  P5",
    "POLICYHOLDER NOTICE", "POLICYHOLDER  NOTICE",
    # AmTrust / AD / AI / DE / JA / NASC / GLF / CLOC
    "AD ", "AI ", "DE ", "JA ", "NASC", "GLF", "CLOC",
    # Auto / Liquor / Cyber / EPL / WC
    "CA ", "CA-",
    "LL ", "LL-", "LL FLIQL",
    "EPL", "CYB", "WPA",
    # Ascot Specialty GL series + admin notices (see property list above)
    "CGA", "CGC", "CGL",
    "ASIC INT", "INT N0", "INT CN",
    # AmTrust complimentary cyber package
    "CY99", "CYDEC", "MKT", "ILSIG", "PN99",
    # Travelers EPLI / claims-made forms (Patch AC)
    "LIA-", "AFE-", "ACF-", "NTC-",
)


# Description keywords that reject a form from PROPERTY forms only. These are kept
# separate from _LIABILITY_DESCRIPTION_KEYWORDS because umbrella/excess quotes
# legitimately carry their own versions of these exclusions (Abuse or Molestation,
# Human Trafficking, Assault and Battery) and must NOT have them stripped.
_PROPERTY_ONLY_REJECT_KEYWORDS = (
    "human trafficking",
    "trafficking and violence protection",
    "abuse or molestation",
    "assault and battery",
    "innkeeper liability",
    "amtrustcyber",
    "liquor liability",
)


# Description-text keywords that mark a form as Liability-side regardless of form_number.
# Catches mis-extracted forms where the form_number field contains the description or where
# the prefix is unusual. Match is case-insensitive substring.
_LIABILITY_DESCRIPTION_KEYWORDS = (
    "general liability coverage form",
    "commercial general liability",
    "designated premises",
    "limitation of coverage to designated",
    "schedule of classes",
    "liability premises schedule",
    "premises schedule",
    "hired auto",
    "non-owned auto",
    "hired and non-owned",
    "punitive or exemplary damages",
    "perfluoroalkyl",
    "communicable or infectious disease",
    "swimming pool barrier",
    "lifesaving equipment",
    "biometric information",
    "exclusion - asbestos",
    "exclusion -toxic",
    "exclusion - cross suits",
    "exclusion -toxic metals",
    "exclusion - microorganisms",
    "exclusion - total liquor",
    "exclusion - injury to employees",
    "amendment of definitions -insured contract",
    "minimum earned premium endorsement",
    "deductible liability insurance",
    "additional insured - mortgagee",
    "additional insured - grantor of franchise",
    "additional insured - lessor",
    "additional insured - manager",
    "additional insured - vendor",
    "policy jacket",
    "nuclear energy liability",
    "amendment of conditions - premium audit",
    "common policy conditions",
    "schedule of forms and endorsements",
    "florida changes - cancellation",
    "florida changes - canc",
    "service of suit",
    "trade sanctions endorsement",
    "civil union or domestic partnership",
    "water related hazard sign",
    "policyholder notice",
    "terrorism insurance coverage",
    "acceptance or rejection of terrorism",
    "rejection of terrorism",
    "employment-related practices exclusion",
    "exclusion - specified therapeutic",
    "exclusion - new entities",
    "exclusion - access or disclosure",
    "silica or silica-related dust",
    "advisory notice to policyholders",
    "claim reporting information",
    "notice of privacy policies",
    "surplus lines producer information",
    "commercial general liability coverage part declarations",
    "common policy declarations",
    "liability for guests' property",
    "guests' property",
    "location schedule",
)


def _is_liability_form_by_description(f: dict) -> bool:
    """True if the form's description matches a known GL/EPLI keyword. Used as a backstop
    when form_number prefix filtering misses an entry (e.g., descriptive form_numbers)."""
    desc = str(f.get("description") or "").lower()
    if not desc:
        return False
    return any(kw in desc for kw in _LIABILITY_DESCRIPTION_KEYWORDS)


# Forms that must ALWAYS survive the property cleaner even though their prefix or
# description matches a reject rule. Carrier property quotes (e.g. Starr) legitimately
# attach IL common-policy forms: IL 00 17 (Common Policy Conditions) and IL P 001
# (OFAC Advisory Notice) appear on the property quote's own attachment schedule.
_PROPERTY_FORM_ALLOWLIST = ("IL 00 17", "IL0017", "IL 0017", "IL P 001", "ILP001", "IL P001")


def _clean_property_forms_endorsements(forms: list) -> list:
    """Strip non-property forms from a property forms_endorsements list. Filters by:
       (a) form_number prefix against _NONPROPERTY_FORM_PREFIXES,
       (b) form description against _LIABILITY_DESCRIPTION_KEYWORDS.
    Either match drops the form."""
    if not isinstance(forms, list):
        return forms or []
    cleaned = []
    for f in forms:
        if not isinstance(f, dict):
            cleaned.append(f)
            continue
        fn = str(f.get("form_number") or "").upper().strip()
        # Rows checked against the carrier's own quote (see _restore_property_quote_forms) stay.
        if f.get("schedule_verified"):
            cleaned.append(f)
            continue
        # Allowlist check — property-legit forms that would otherwise be rejected
        if fn and any(fn.startswith(p) for p in _PROPERTY_FORM_ALLOWLIST):
            cleaned.append(f)
            continue
        # Prefix check
        if fn and any(fn.startswith(p) for p in _NONPROPERTY_FORM_PREFIXES):
            continue
        # Description check (catches descriptive form_numbers and rare prefixes)
        if _is_liability_form_by_description(f):
            continue
        # Property-only description check (liability exclusions that umbrella
        # quotes legitimately carry but property never does)
        _desc_l = str(f.get("description") or "").lower()
        if _desc_l and any(kw in _desc_l for kw in _PROPERTY_ONLY_REJECT_KEYWORDS):
            continue
        cleaned.append(f)
    return cleaned


# Interline forms on the property quote itself (Nov 5 2026, Harp Hotels Inc, Tower Hill / Lloyd's
# property quote QT0000152418): the cleaner above drops every ISO "IL" form from a property
# section, because GL quotes carry IL forms that GPT sometimes copies into property. A property
# quote prints IL forms of its own, so 10 of the 35 forms on Tower Hill's Form Schedule went
# missing from the proposal, six of them exclusions (War and Civil War, Microorganism, Asbestos,
# Radioactive Contamination, Computer-Related Losses, Electromagnetic / Geomagnetic Storm), plus
# the TRIA cap and disclosure, Protective Safeguards and EC 00 17 Common Policy Conditions.
# A form the cleaner removed goes back when its number is printed in the property quote's own
# file and it is not a liability form (no GL/auto/liquor/umbrella prefix, "liability" nowhere in
# its title, none of the hospitality liability exclusions).
_HARD_LIABILITY_FORM_PREFIXES = tuple(p for p in _NONPROPERTY_FORM_PREFIXES if not p.startswith("IL"))


def _restorable_property_form(f) -> bool:
    if not isinstance(f, dict):
        return False
    fn = str(f.get("form_number") or "").upper().strip()
    desc = str(f.get("description") or "").lower()
    if not fn or "liability" in desc or any(kw in desc for kw in _PROPERTY_ONLY_REJECT_KEYWORDS):
        return False
    return not any(fn.startswith(p) for p in _HARD_LIABILITY_FORM_PREFIXES)


def _form_base_compact(fn) -> str:
    """'IL 04 64 (01/38)' -> 'IL0464' (an edition in parentheses dropped, punctuation gone)."""
    return re.sub(r"[^A-Z0-9]", "", re.sub(r"\([^)]*\)", " ", str(fn or "").upper()))


def _restore_property_quote_forms(cov_key: str, cov: dict, original: list, cleaned: list, items: list):
    """Put back the forms the property cleaner removed that the property quote itself prints.
    Returns (forms, restored_rows, source_file); the forms keep the quote's own order."""
    kept_ids = {id(x) for x in cleaned}
    cand = [x for x in original if id(x) not in kept_ids and _restorable_property_form(x)]
    if not cand or not items:
        return cleaned, [], ""
    from forms_schedule_audit import pick_source_text
    text, fname = pick_source_text(items, str((cov or {}).get("carrier") or ""), cov_key, cov)
    if not text:
        return cleaned, [], ""
    blob = re.sub(r"[^A-Z0-9]", "", text.upper())
    have = {_form_base_compact(x.get("form_number")) for x in cleaned if isinstance(x, dict)}
    back = {}
    for f in cand:
        base = _form_base_compact(f.get("form_number"))
        if len(base) < 4 or base in have or base not in blob:
            continue
        g = dict(f)
        g["schedule_verified"] = True     # printed on the carrier's own quote: no later filter drops it
        back[id(f)] = g
        have.add(base)
    if not back:
        return cleaned, [], fname
    merged = [back.get(id(x), x) for x in original if id(x) in kept_ids or id(x) in back]
    return merged, list(back.values()), fname


# Form-number tokens that mark a form as UMBRELLA / EXCESS-native regardless of the
# carrier prefix in front of them: "HSIC CX ES 01 44", "HSIC EX DS 01", "CX 21 13",
# "HS XS 001", "CSXC 100", "EXL 003", "CU 21 23", "XS 100". A form number carrying one
# of these tokens is NEVER rejected from an umbrella section by any prefix rule.
_UMBRELLA_NATIVE_TOKEN_RE = re.compile(
    r"(?:^|[\s\-_/])(?:CX|XS|CU|UMB|UMBR|UMBRELLA|EXL|EXS|EXC|EXCESS|CSXC|NXLL|SCU|SCX|XSL|EX)(?=$|[\s\-_/\d])"
)


def _is_umbrella_native_form_number(form_number) -> bool:
    fn = str(form_number or "").upper().strip()
    if not fn:
        return False
    return bool(_UMBRELLA_NATIVE_TOKEN_RE.search(fn))


_EXCLUSION_DESC_RE = re.compile(r"EXCLU|LIMITATION|SUBLIMIT|REDUCED LIMIT|RETAINED LIMIT|NOT COVERED", re.I)


def _is_exclusion_form(f) -> bool:
    """True when the form description reads like an exclusion / limitation. These
    are the rows whose omission creates an E&O exposure, so no cleaner may drop
    them from the coverage they were extracted for."""
    if not isinstance(f, dict):
        return False
    return bool(_EXCLUSION_DESC_RE.search(str(f.get("description") or "")))


# Description keywords that reject a form from an UMBRELLA list. Deliberately much
# narrower than _LIABILITY_DESCRIPTION_KEYWORDS (which is a PROPERTY cleaner): excess
# policies legitimately carry their own Nuclear, Silica, Punitive, EPL, PFAS,
# Communicable Disease, Minimum Earned, Service of Suit and Forms Schedule forms,
# and the old cleaner was throwing all of those away. Only GL-structural forms that
# can never belong to an excess policy are listed here.
_UMBRELLA_DESCRIPTION_REJECT_KEYWORDS = (
    "commercial general liability coverage form",
    "general liability coverage form",
    "commercial general liability coverage part declarations",
    "commercial general liability declarations",
    "limitation of coverage to designated",
    "schedule of classes",
    "liability premises schedule",
    "hired auto liability insurance",
    "non-owned auto liability insurance",
    "hired and non-owned auto liability insurance",
    "deductible liability insurance",
    "swimming pool barrier",
    "lifesaving equipment",
    "water related hazard sign",
    "liability for guests' property",
    "guests' property",
    "location schedule",
    "products/completed operations hazard redefined",
)


def _clean_umbrella_forms_endorsements(forms: list) -> list:
    """Strip non-umbrella forms from an umbrella forms_endorsements list.

    Rules (Sep 15 2026 rewrite after the Neptune Lodging / Houston Specialty miss):
      * A form number carrying an umbrella-native token (CX, XS, EX, CU, CSXC...) is
        always kept, whatever carrier prefix sits in front of it.
      * Exclusion / limitation rows are always kept — an umbrella that silently
        loses its Firearms or Sublimits exclusion is an E&O, a stray GL row is not.
      * Otherwise reject by _NONUMBRELLA_FORM_PREFIXES, then by the narrow
        _UMBRELLA_DESCRIPTION_REJECT_KEYWORDS list (GL-structural forms only).
    """
    if not isinstance(forms, list):
        return forms or []
    cleaned = []
    for f in forms:
        if not isinstance(f, dict):
            cleaned.append(f)
            continue
        fn = str(f.get("form_number") or "").upper().strip()
        if _is_umbrella_native_form_number(fn) or _is_exclusion_form(f):
            cleaned.append(f)
            continue
        if fn and any(fn.startswith(p) for p in _NONUMBRELLA_FORM_PREFIXES):
            logger.warning(f"Umbrella forms cleaner: dropped by prefix -> {fn} | {f.get('description', '')}")
            continue
        desc_l = str(f.get("description") or "").lower()
        if desc_l and any(kw in desc_l for kw in _UMBRELLA_DESCRIPTION_REJECT_KEYWORDS):
            logger.warning(f"Umbrella forms cleaner: dropped by description -> {fn} | {f.get('description', '')}")
            continue
        cleaned.append(f)
    return cleaned


_GL_AUDIT_REJECT_PREFIXES = (
    "CP ", "CP0", "CP1", "PR 0", "PR 9", "HSIC SP", "HSIC PR", "SSPN", "LMA", "6133",
    "TC ", "VR ", "EC ", "EB ", "EB0", "EB-", "MS PR",
    "EMD", "EMO", "EGD", "PN0", "CA ", "CA-", "WC ", "CYB ", "EPL", "LL ", "LL-",
    "CSXC", "EXL ", "HS XS", "CX ", "CU ",
)


def _forms_audit_reject_factory(coverage_key: str):
    """Veto function handed to forms_schedule_audit so that, when one PDF carries two
    quotes, a sibling coverage's rows are not appended to this coverage. Exclusion rows
    and umbrella-native numbers are never vetoed from an umbrella section."""
    key = (coverage_key or "").lower()
    if key.startswith("umbrella"):
        def _veto(f):
            fn = str(f.get("form_number") or "").upper().strip()
            if _is_umbrella_native_form_number(fn) or _is_exclusion_form(f):
                return False
            if fn.startswith("IL"):
                # IL jacket / TRIA disclosure forms literally on the excess schedule stay.
                return False
            if fn and any(fn.startswith(p) for p in _NONUMBRELLA_FORM_PREFIXES):
                return True
            desc_l = str(f.get("description") or "").lower()
            return bool(desc_l and any(kw in desc_l for kw in _UMBRELLA_DESCRIPTION_REJECT_KEYWORDS))
        return _veto
    if key.startswith("general_liability"):
        def _veto(f):
            fn = str(f.get("form_number") or "").upper().strip()
            if _is_umbrella_native_form_number(fn):
                return True
            return bool(fn and any(fn.startswith(p) for p in _GL_AUDIT_REJECT_PREFIXES))
        return _veto
    return None


def _dedup_forms_endorsements(forms: list) -> list:
    """Collapse duplicate forms listed twice on the same quote — typically once
    plain and once with an edition date ('PR 002' vs 'PR 002 (03/23)'). Merges
    ONLY when the descriptions match exactly (case/whitespace-insensitive) and one
    compacted form number is a prefix of the other; keeps the longer, more
    specific number. Safe for all coverage types."""
    if not isinstance(forms, list) or len(forms) < 2:
        return forms if isinstance(forms, list) else (forms or [])
    import re as _re_d
    kept = []  # entries: [compact_number, normalized_desc, form_dict]
    for f in forms:
        if not isinstance(f, dict):
            kept.append([None, None, f])
            continue
        num = str(f.get("form_number") or "").upper()
        compact = _re_d.sub(r'[^A-Z0-9]', '', num)
        desc_l = " ".join(str(f.get("description") or "").lower().split())
        merged = False
        for entry in kept:
            c2, d2 = entry[0], entry[1]
            if not compact or not c2 or d2 != desc_l:
                continue
            if compact.startswith(c2) or c2.startswith(compact):
                if len(compact) > len(c2):
                    entry[0], entry[2] = compact, f
                merged = True
                break
        if not merged:
            kept.append([compact, desc_l, f])
    return [e[2] for e in kept]


EXTRACTION_SYSTEM_PROMPT = """You are an expert insurance data extraction assistant specializing in hotel and hospitality insurance. You extract structured data from insurance quote documents.

CRITICAL RULES:
1. Extract EVERY form and endorsement number with full description and date
2. NEVER summarize - list everything exactly as shown
3. NEVER write "Additional forms as listed in policy"
4. Extract additional coverages ONLY if they literally appear in the quote. If a peril or coverage is not mentioned, OMIT it from additional_coverages - do NOT invent a row. Only use "Excluded" or "NOT COVERED" when the document literally contains those exact words, a $0 limit, or an explicit exclusion.
5. For Property Flood and Earthquake: include ONLY if the quote explicitly lists them with a limit, "Excluded", "Not Covered", or a $0 value. If the quote is silent on them, OMIT (do not assume excluded and do not emit a row).
6. Include ALL taxes, fees, surcharges in premium calculations
7. TRIA / terrorism: put the terrorism charge in tria_premium. Do NOT subtract it from premium or total_premium when the quote's printed premium or total already includes it (Berkley lists "Terrorism Coverage $125" inside its Total Advance Premium, so premium = the printed Total Premium and total_premium = the printed "Total including Premium, Surcharges, Taxes and Fees"). Leave it out only when the quote shows it as an optional charge that is NOT part of its printed total.
7a. A line printed INSIDE another quote's premium (an EPL / Employment-Related Practices coverage part, liquor, hired and non-owned auto or workplace violence inside a GL quote; equipment breakdown inside a property quote) may be extracted as its own coverage for its limits and terms, but then subtract its premium from the host coverage's premium and total_premium, so the lines from that one quote add up to the quote's printed total. Never count the same premium in two coverages.
8. Extract ALL deductibles
8a. Do NOT include deductibles for perils that are "NOT COVERED" in the sublimits section (e.g., if Named Windstorm sublimit is "NOT COVERED", do NOT extract a Named Windstorm/Named Storm deductible)
9. Extract ALL limits
10. Note carrier name and whether admitted or non-admitted
11. Property additional_coverages is a LITERAL PASS-THROUGH of the "Additional Coverages", "Policy Coverages", "Sublimits", or "Extensions of Coverage" section of the quote. Extract EVERY line item literally present with its exact limit - do NOT add line items that are not in the document, and do NOT drop any that are. Business Income w/ Extra Expense, Ordinance or Law (A/B/C), Equipment Breakdown components (Data Restoration, Hazardous Substances, Spoilage), Debris Removal, Pollutant Cleanup, Valuable Papers, Accounts Receivable, Water Backup, Outdoor Signs, etc. must flow through exactly as written when present, and must be OMITTED when not present.
12. Property forms_endorsements: HARD RULE - emit ONLY form numbers that LITERALLY appear on a dedicated "Form Schedule", "Schedule of Forms", "Schedule of Forms and Endorsements", or "Forms and Endorsements" page within the PROPERTY section of this quote. You are FORBIDDEN from generating forms from training data, generic ISO boilerplate (CP DS 00, CP 00 90, CP 99 03, CP 17 96, CP 17 97, CP 04 21, CP 01 54, IL 00 21, IL 09 99, etc.), or carrier templates. If no such schedule page is found in the PROPERTY section, return "forms_endorsements": [] and add a string to warnings: "Property forms schedule page not found - forms intentionally empty". DO NOT GUESS. DO NOT SYNTHESIZE.
13. GL forms_endorsements: HARD RULE - emit ONLY form numbers that LITERALLY appear on a dedicated forms schedule page within the GL section. If absent, return "forms_endorsements": [] and add a warning. DO NOT synthesize or fill in from training data.
14. GL designated_premises is MANDATORY when CG2144/NXLL110 form exists - extract ALL addresses
15. GL schedule_of_classes MUST include ALL class codes with actual dollar exposure amounts
16. Named insureds MUST be exact legal entity names from the quote - do NOT concatenate hotel brand names into entity names
17. For carrier names: Use the ISSUING carrier name (e.g., "Associated Industries Insurance Company" or "Technology Insurance Company" for AmTrust policies, "Palms Insurance Company" for Palms). Do NOT use the wholesale broker name as the carrier. For RT Specialty quotes: RT Specialty (RSG Specialty) is a WHOLESALE BROKER, NOT the carrier. The issuing carrier is typically "Certain Underwriters at Lloyd's, London" placed through the Owners First Association program. Use "Certain Underwriters at Lloyd's, London" as the carrier name. Similarly, CRC, Amwins, Burns & Wilcox are wholesale brokers — always use the actual issuing carrier.
18. Property coinsurance: emit ONE entry per coverage that LITERALLY has a coinsurance value, monthly limitation, or valuation label in the quote. If the quote shows "Business Income with Extra Expense - 1/6", emit {"coverage": "Business Income", "limitation": "1/6"}. If a coverage has NO coinsurance value shown in the quote, OMIT it - do NOT emit "NOT SHOWN", "N/A", "Blank", or placeholder text.
19. For LAYERED property programs with multiple carriers: Use "property" for the primary layer, "excess_property" for the first excess layer, and "excess_property_2" for the second excess layer. Each layer has its own carrier, limits, deductibles, forms, coinsurance, and subjectivities.
20. COMPETING / ALTERNATIVE QUOTES FOR THE SAME COVERAGE TYPE: When the uploaded documents contain quotes from DIFFERENT carriers for the SAME coverage type (e.g., two separate property quotes from Starr and Markel, or two GL quotes from different carriers), you MUST extract ALL of them. Use the base key for the first quote (e.g., "property") and append "_alt_1", "_alt_2" etc. for additional competing quotes of the same type (e.g., "property_alt_1", "general_liability_alt_1"). Each alternative quote gets its own full coverage entry with carrier, premium, limits, forms, subjectivities, etc. - identical structure to the primary. IMPORTANT: Do NOT discard or merge competing quotes. If two different carriers each provide a property quote, both must appear in the output. Look at the FILE headers to identify separate quote documents from different carriers.
    a) MULTIPLE GL POLICIES FOR DIFFERENT INSUREDS IN ONE PROGRAM: When two GL quotes are uploaded and the Named Insured differs between them (e.g., one carrier issues GL to the management company 'ABC Hospitality Management, Inc.' and another issues GL to a property-owning entity like 'Premier Hotels, LLC' for a specific location), treat this as TWO parallel GL policies that will BOTH bind. Extract the first as "general_liability" and the second as "general_liability_alt_1". Do NOT drop either one just because the insureds don't match the 'primary' named insured. Do NOT merge their limits or premiums into a single entry. Each policy retains its own carrier, premium, limits, forms, and named insured.
21. Property coverage_by_location is MANDATORY for multi-location/multi-building quotes. When the quote shows a "COVERAGE SUMMARY" or "DESCRIPTION OF PREMISES" table with per-premise/per-building values (Building, BPP, Business Income amounts per location), extract EACH row into coverage_by_location. The "limits" array should contain the TOTAL/COMBINED values, while coverage_by_location has the per-location breakdown. Do NOT combine per-location values into single limits.

Return your extraction as a JSON object with the following structure. Only include sections that are present in the documents."""

EXTRACTION_USER_PROMPT = """Extract ALL insurance data from the following quote document(s). Return a JSON object.

The JSON structure should be:
{{
  "client_info": {{
    "named_insured": "Full legal name",
    "dba": "DBA name if any",
    "address": "Full address",
    "entity_type": "LLC/Corp/etc",
    "effective_date": "MM/DD/YYYY",
    "expiration_date": "MM/DD/YYYY",
    "sales_exposure_basis": "Revenue/payroll amount if shown"
  }},
  "coverages": {{
    "property": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "A+ XV or similar",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "tria_premium": 0,
      "tiv": "$X Total Insured Value from quote or SOV (e.g., $56,390,000)",
      "limits": [
        {{"description": "Building", "limit": "$X"}},
        {{"description": "Business Personal Property", "limit": "$X"}},
        {{"description": "Business Income", "limit": "ALS or $X"}}
      ],
      "coverage_by_location": [
        {{"premise": 1, "building": 1, "address": "Street Address, City, ST ZIP", "building_value": "$X", "bpp_value": "$X", "business_income": "$X or ALS", "other_values": {{"Outside Signs": "$X"}}, "cause_of_loss": "Special or Basic", "coinsurance": "80%", "valuation": "RC or ACV"}}
      ],
      "deductibles": [
        {{"description": "All Other Perils", "amount": "$X"}},
        {{"description": "Named Storm", "amount": "X% or $X"}},
        {{"description": "Wind/Hail", "amount": "$X"}}
      ],
      "additional_coverages": [
        {{"description": "Line item exactly as written in quote (e.g., Business Income with Extra Expense Coverage - 1/6)", "limit": "exact limit from quote (e.g., $2,100,000)"}}
      ],
      "coinsurance": [
        {{"coverage": "Exact coverage label from quote (e.g., Building, Business Personal Property, Business Income)", "percentage": "exact percentage from quote if shown (e.g., 80%)", "limitation": "exact monthly limitation from quote if shown (e.g., 1/6)"}}
      ],
      "valuation": "Replacement Cost or Actual Cash Value or Agreed Value",
      "forms_endorsements": [
        {{"form_number": "CP 00 10 06/07", "description": "Building and Personal Property Coverage Form"}}
      ],
      "subjectivities": ["List of binding requirements"],
      "warrants": [
        {{"condition": "Warrant condition (e.g., No aluminum wiring)", "consequence": "Cause(s) of loss excluded if not maintained (e.g., Fire)"}}
      ],
      "policy_attachments": ["List of policy attachment/endorsement titles from the Remarks or Policy Attachments section of the property quote (e.g., Appraisal Clause Amendment, Asbestos Exclusion, Scheduled Limit of Liability)"]
    }},
    "excess_property": {{
      "carrier": "Excess property layer 1 carrier name (e.g., Kinsale)",
      "carrier_admitted": true or false,
      "am_best_rating": "A+ XV or similar",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "tria_premium": 0,
      "layer_description": "$Xm xs $Xm (e.g., $10,000,000 xs $10,000,000)",
      "tiv": "$X Total Insured Value",
      "limits": [
        {{"description": "Per Occurrence", "limit": "$X"}},
        {{"description": "Excess Of", "limit": "$X"}}
      ],
      "deductibles": [
        {{"description": "All Other Perils", "amount": "As per underlying or $X"}},
        {{"description": "Named Storm", "amount": "As per underlying or $X"}}
      ],
      "coinsurance": [
        {{"coverage": "Building", "percentage": "0% or N/A or per underlying"}}
      ],
      "forms_endorsements": [
        {{"form_number": "XPF1000-1224", "description": "Excess Property Insurance Policy Declarations"}}
      ],
      "subjectivities": ["List of binding requirements"]
    }},
    "excess_property_2": {{
      "carrier": "Excess property layer 2 carrier name (e.g., Gotham via Coaction)",
      "carrier_admitted": true or false,
      "am_best_rating": "A+ XV or similar",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "tria_premium": 0,
      "layer_description": "$Xm xs $Xm (e.g., $10,050,000 xs $20,000,000)",
      "tiv": "$X Total Insured Value",
      "limits": [
        {{"description": "Per Occurrence", "limit": "$X"}},
        {{"description": "Excess Of", "limit": "$X"}}
      ],
      "deductibles": [
        {{"description": "All Other Perils", "amount": "As per underlying or $X"}},
        {{"description": "Named Storm", "amount": "As per underlying or $X"}}
      ],
      "coinsurance": [
        {{"coverage": "Building", "percentage": "0% or N/A or per underlying"}}
      ],
      "forms_endorsements": [
        {{"form_number": "PN049937", "description": "How to Report a Claim"}}
      ],
      "subjectivities": ["List of binding requirements"]
    }},
    "general_liability": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "tria_premium": 0,
      "gl_deductible": "$X Per Occurrence (or $0 if none)",
      "deductibles": [
        {{"description": "General Liability - Bodily Injury & Property Damage", "amount": "$X Per Occurrence"}},
        {{"description": "Liquor Liability", "amount": "$X Each Common Cause"}},
        {{"description": "Employee Benefits Liability", "amount": "$X Each Employee"}}
      ],
      "defense_basis": "In Addition to Limits or Within Limits",
      "limits": [
        {{"description": "Each Occurrence", "limit": "$X"}},
        {{"description": "General Aggregate", "limit": "$X"}},
        {{"description": "Products/Completed Operations", "limit": "$X"}},
        {{"description": "Personal & Advertising Injury", "limit": "$X"}},
        {{"description": "Damage to Rented Premises", "limit": "$X"}},
        {{"description": "Medical Payments", "limit": "$X"}},
                    {{"description": "Employee Benefits - Each Claim", "limit": "$X"}},
                    {{"description": "Employee Benefits - Aggregate", "limit": "$X"}},
                    {{"description": "Sexual Abuse - Each Act", "limit": "$X"}},
                    {{"description": "Sexual Abuse - Aggregate", "limit": "$X"}},
                    {{"description": "Hired & Non-Owned Auto", "limit": "$X"}},
                    {{"description": "Assault and Battery - Each Event", "limit": "$X"}},
                    {{"description": "Assault and Battery - Aggregate", "limit": "$X"}}
      ],
      "aggregate_applies": "Per Location or Per Policy",
                "total_sales": "$X (total gross sales from rate basis line, e.g. $1,151,719)",
      "schedule_of_classes": [
        {{"location": "Loc 1", "address": "Street Address", "brand_dba": "Hotel Brand or DBA Name", "classification": "Hotels/Motels", "class_code": "XXXXX", "rate": "Rate per $100 or flat amount", "exposure_basis": "Sales/Revenue/Area/Units", "exposure": "$X or number", "premium": "$X"}}
      ],
      "additional_coverages": [
        {{"description": "Coverage name", "limit": "$X", "deductible": "$X"}}
      ],
      "designated_premises": [
        "Full address 1 from CG2144/NXLL110 designated premises form",
        "Full address 2"
      ],
      "forms_endorsements": [
        {{"form_number": "CG 00 01 04/13", "description": "Commercial General Liability Coverage Form"}}
      ],
      "subjectivities": []
    }},
    "umbrella": {{
      "carrier": "Primary layer carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "tria_premium": 0,
      "limits": [
        {{"description": "Each Occurrence", "limit": "$X"}},
        {{"description": "Aggregate", "limit": "$X"}},
        {{"description": "Self-Insured Retention", "limit": "$X"}}
      ],
      "underlying_insurance": [
        {{"carrier": "Carrier", "coverage": "Auto Liability", "limits": "$X CSL"}},
        {{"carrier": "Carrier", "coverage": "General Liability", "limits": "$X Occ / $X Agg"}}
      ],
      "tower_structure": [
        {{"layer": "Primary", "carrier": "Carrier", "limits": "$5M xs Primary", "premium": 0, "total_cost": 0}}
      ],
      "first_dollar_defense": true,
      "tria_included": true,
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "umbrella_layer_2": {{
      "carrier": "Second layer carrier name (if a second excess layer exists)",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Each Occurrence", "limit": "$X"}},
        {{"description": "Aggregate", "limit": "$X"}}
      ],
      "tower_structure": [
        {{"layer": "2nd Excess", "carrier": "Carrier", "limits": "$5M xs $5M", "premium": 0, "total_cost": 0}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "umbrella_layer_3": {{
      "carrier": "Third layer carrier name (if a third excess layer exists)",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Each Occurrence", "limit": "$X"}},
        {{"description": "Aggregate", "limit": "$X"}}
      ],
      "tower_structure": [
        {{"layer": "3rd Excess", "carrier": "Carrier", "limits": "$5M xs $10M", "premium": 0, "total_cost": 0}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "workers_comp": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Workers Compensation", "limit": "Statutory"}},
        {{"description": "EL - Each Accident", "limit": "$X"}},
        {{"description": "EL - Disease Policy Limit", "limit": "$X"}},
        {{"description": "EL - Disease Each Employee", "limit": "$X"}}
      ],
      "deductible": {{"amount": "$X", "type": "Per Claim or Per Accident"}},
      "rating_basis": [
        {{"state": "XX", "location": "1", "class_code": "XXXX", "classification": "Hotels", "payroll": "$X", "rate": "X.XX (manual rate per $100 of payroll)", "premium": "$X"}}
      ],
      "premium_development": [
        {{"item": "Each rating step between the manual premium and the final premium, in order (increased limits, small employer credit, schedule rating, experience mod, premium discount, expense constant, terrorism, catastrophe)", "factor": "printed factor (e.g. -0.300)", "amount": "$X"}}
      ],
      "policy_period": "MM/DD/YYYY - MM/DD/YYYY",
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "equipment_breakdown": {{
      "carrier": "Carrier name (e.g., The Phoenix Insurance Company for Travelers EnergyMax 21)",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Total Limit per Breakdown", "limit": "$X"}},
        {{"description": "Property Damage", "limit": "$X or Included"}},
        {{"description": "Business Income / Extra Expense", "limit": "$X or Included or ALS"}},
        {{"description": "Service Interruption", "limit": "$X or Included"}},
        {{"description": "Spoilage", "limit": "$X or Included"}},
        {{"description": "Hazardous Substances", "limit": "$X or Included"}},
        {{"description": "Data Restoration", "limit": "$X or Included"}},
        {{"description": "Demolition / Increased Cost of Construction", "limit": "$X or Included"}},
        {{"description": "Newly Acquired Locations", "limit": "$X or Included"}},
        {{"description": "Pollutant Cleanup and Removal", "limit": "$X or Included"}}
      ],
      "deductibles": [
        {{"description": "Property Damage Deductible", "amount": "$X"}},
        {{"description": "Business Income Deductible", "amount": "$X or X hours"}},
        {{"description": "Service Interruption Waiting Period", "amount": "X hours"}}
      ],
      "additional_coverages": [
        {{"description": "Coverage extension or sublimit", "limit": "$X"}}
      ],
      "coverage_by_location": [
        {{"premise": 1, "building": 1, "address": "Street, City, ST ZIP",
         "limit_per_breakdown": "$X", "bi_extension": "$X or ALS"}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "commercial_auto": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Liability CSL", "limit": "$X"}},
        {{"description": "Uninsured Motorist", "limit": "$X"}},
        {{"description": "Medical Payments", "limit": "$X"}}
      ],
      "deductibles": [
        {{"description": "Vehicle 1 - Comprehensive", "amount": "$X"}},
        {{"description": "Vehicle 1 - Collision", "amount": "$X"}}
      ],
      "vehicle_schedule": [
        {{"year": "XXXX", "make": "Make", "model": "Model", "vin": "VIN", "garage_location": "Garaging zip or city", "comprehensive_deductible": "$X", "collision_deductible": "$X"}}
      ],
      "drivers": [
        {{"name": "Driver name as printed", "points": "0"}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "terrorism": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Certified Acts of Terrorism", "limit": "$X or Policy Limit"}},
        {{"description": "Non-Certified Acts / Active Assailant", "limit": "$X or N/A"}}
      ],
      "liability_extension": {{
        "title": "Title of the policy's liability extension endorsement, e.g. General Liability Extension (Act of Terrorism, Act of Sabotage) (Claims Made and Reported)",
        "limit": "$X each and every claim / $X aggregate",
        "deductible": "$X each and every claim",
        "trigger": "Claims made and reported / Claims made / Occurrence",
        "retroactive_date": "MM/DD/YYYY",
        "defense_within_limits": true,
        "part_of_sum_insured": true
      }},
      "additional_coverages": [
        {{"description": "Coverage name", "limit": "$X"}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "active_assailant": {{
      "carrier": "Insurer name (e.g., Beazley Excess and Surplus Insurance, Inc.)",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "policy_form": "Policy form name and number (e.g., Deadly Weapons Protection Insurance Policy F00857 042022 ed.)",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Each Deadly Weapon Event", "limit": "$X"}},
        {{"description": "Annual Aggregate", "limit": "$X"}}
      ],
      "deductibles": [
        {{"description": "Each Deadly Weapon Event", "amount": "$X"}}
      ],
      "additional_coverages": [
        {{"description": "Section or sublimit name (e.g. Medical Expenses, Accidental Death & Dismemberment, Counselling Services, Funeral Expenses, Business Interruption Extension)", "limit": "$X each person / $X each event / $X aggregate"}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "crime": {{
      "carrier": "Carrier name (e.g., Federal Insurance Company for Chubb)",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "insuring_clauses": [
        {{"clause": "Employee Theft", "limit": "$X", "retention": "$X"}},
        {{"clause": "Forgery or Alteration", "limit": "$X", "retention": "$X"}},
        {{"clause": "Inside the Premises - Theft of Money & Securities", "limit": "$X", "retention": "$X"}},
        {{"clause": "Inside the Premises - Robbery/Safe Burglary of Other Property", "limit": "$X", "retention": "$X"}},
        {{"clause": "Outside the Premises", "limit": "$X", "retention": "$X"}},
        {{"clause": "Computer and Funds Transfer Fraud", "limit": "$X", "retention": "$X"}},
        {{"clause": "Money Orders and Counterfeit Money", "limit": "$X", "retention": "$X"}},
        {{"clause": "Social Engineering Fraud", "limit": "$X", "retention": "$X"}}
      ],
      "limits": [
        {{"description": "Per Loss Limit", "limit": "$X"}},
        {{"description": "Aggregate Limit", "limit": "$X"}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "cyber": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "limits": [
        {{"description": "Aggregate Limit", "limit": "$X"}},
        {{"description": "Retention/Deductible", "limit": "$X"}}
      ],
      "additional_coverages": [
        {{"description": "Coverage name", "limit": "$X"}}
      ],
      "forms_endorsements": [],
      "subjectivities": []
    }},
    "epli": {{
      "carrier": "Carrier name",
      "carrier_admitted": true or false,
      "am_best_rating": "Rating",
      "premium": 0,
      "taxes_fees": 0,
      "total_premium": 0,
      "defense_provisions": "Duty to Defend or Non-Duty to Defend",
      "limits": [
        {{"description": "EPL Aggregate Limit of Liability", "limit": "$X"}},
        {{"description": "Third Party Discrimination / Harassment", "limit": "$X or N/A"}},
        {{"description": "Additional Defense Limit", "limit": "$X or N/A"}},
        {{"description": "Retention Per Claim", "limit": "$X"}}
      ],
      "additional_coverages": [
        {{"description": "Sublimit name (e.g. Wage and Hour Defense Costs, Workplace Violence Expenses, Immigration Claim Investigation, WARN Act Defense, Biometric Claims Defense, Employee Privacy Violation Defense)", "limit": "$X"}}
      ],
      "notable_endorsements": [
        {{"description": "Endorsement name", "detail": "Coverage detail (e.g. Yes - absolute language, Excluded, Sublimited)"}}
      ],
      "continuity_date": "Continuity Date exactly as shown, incl. separate Wrongful Employment Practices / Third Party dates if listed",
      "prior_pending_date": "Prior and Pending Proceeding Date exactly as shown, incl. separate dates if listed",
      "extended_reporting_period": "Liability Coverage Extended Reporting Period terms (e.g. 75% additional premium / 12 additional months)",
      "forms_endorsements": [],
      "subjectivities": []
    }}
  }},
  "named_insureds": [
    {{"name": "Full legal entity name", "dba": "DBA/trade name if shown"}}
  ],
  "additional_named_insureds": [
    {{"name": "Entity name", "dba": "DBA if shown"}}
  ],
  "additional_insureds": [
    {{"name": "Entity or person name", "relationship": "Franchisor/Mortgagee/Manager/etc", "description": "Additional details"}}
  ],
  "additional_interests": [
    {{"type": "Mortgagee/Loss Payee/etc", "name_address": "Full name and address", "description": "Description"}}
  ],
  "locations": [
    {{"number": "1", "name": "Property/Hotel name or DBA", "corporate_entity": "Entity name", "address": "Street", "city": "City", "state": "ST", "zip": "XXXXX", "description": "Hotel/Motel", "tiv": 0}}
  ],
  "expiring_premiums": {{
    "property": 0,
    "excess_property": 0,
    "excess_property_2": 0,
    "general_liability": 0,
    "umbrella": 0,
    "workers_comp": 0,
    "equipment_breakdown": 0,
    "commercial_auto": 0,
    "total": 0
  }},
  "payment_options": [
    {{"carrier": "Carrier", "coverage_type": "Property, General Liability, Umbrella / Excess, Workers Compensation, Crime, Terrorism, Equipment Breakdown, EPLI, Cyber, Flood, Auto", "terms": "Payment terms (exclude commission/broker fee info)", "mep": "Minimum earned premium"}}
  ],
  "warnings": ["String entries describing any value the extractor could not verify (e.g., Property forms schedule page not found - forms intentionally empty)"]
}}

IMPORTANT:
- COVERAGE CLASSIFICATION: A standalone terrorism/TRIA policy is NOT general liability. If a document is from Lloyd's of London, AEGIS, or similar and covers ONLY terrorism/TRIA/certified acts of terrorism (with or without an active assailant extension), classify it as "terrorism" NOT "general_liability". General Liability covers bodily injury, property damage, personal & advertising injury with occurrence/aggregate limits. Terrorism covers certified/non-certified acts of terrorism. If a single policy bundles both, put the terrorism portion in "terrorism" and the GL portion in "general_liability".
- ACTIVE ASSAILANT / DEADLY WEAPONS PROTECTION: a standalone active assailant, active shooter or deadly weapons protection policy (Beazley "Deadly Weapons Protection", Lloyd's or McGowan "Active Assailant" / "Active Shooter") is coverage_type "active_assailant". It is NOT "terrorism", "workplace_violence", "crime" or "general_liability", even though the quote attaches TRIA / certified acts of terrorism notices. limits = the sum insured each deadly weapon event and the annual aggregate. deductibles = the deductible each event. additional_coverages = one row for each section or sublimit of the declarations with its amounts (Medical Expenses each person, Accidental Death & Dismemberment each person, Crisis Management Services, Counselling Services, Funeral Expenses, Business Interruption Extension). forms_endorsements = the policy form and every endorsement listed under "Endorsements Effective at Inception". subjectivities = each item printed under "Subjectivities". When the quote prints more than one Quote Option, use Option 1 and name the others in warnings. An active assailant extension INSIDE a terrorism and sabotage policy is not this coverage: it stays a limits row of "terrorism".
- TERRORISM LIABILITY EXTENSION: Terrorism policies (AEGIS Terror Shield, Lloyd's terrorism and sabotage) often attach a liability endorsement with its OWN schedule, e.g. "General Liability Extension (Act of Terrorism, Act of Sabotage) (Claims Made and Reported)" with "Limit of Liability: USD 2,000,000 each and every Claim and in the aggregate", "Deductible: USD 5,000 each and every Claim", "Retroactive Date: 30 October 2026". It belongs to the terrorism coverage: fill terrorism.liability_extension and add a terrorism limits row "Terrorism Liability (General Liability Extension)". It is NEVER the general_liability coverage, even though its title says General Liability.
- WORKERS COMPENSATION: workers compensation is written by admitted (licensed) carriers - set carrier_admitted true unless the quote explicitly says surplus lines or non-admitted. limits = "Workers Compensation" Statutory plus the three Employers Liability limits ("Liability Limit: 1000/1000/1000" = $1,000,000 each accident / disease policy limit / disease each employee). rating_basis.rate is the manual rate per $100 of payroll: the number that reproduces the row premium (payroll / 100 x rate). Markel / mPortal quotes print Payroll, Net Rate, PR Net Rate, Rate, Premium - the net rates (marked *) are for comparison only. premium and total_premium = the Final Premium. State fraud warnings and policyholder notices are not forms; list forms only from a forms schedule.
- PROGRAM / MEMBER UMBRELLA QUOTES: Great Point Insurance and similar member programs print the program sponsor that holds the master policy as "Named Insured" (e.g. "Named Insured: Paramount Real Estate Group, Inc." ... "Insured: <client>", "offered through the Paramount Real Estate Group, Inc.", "Member Coverage Period"). The sponsor is NOT an insured of this client: never put it in named_insureds, additional_named_insureds or client_info; the umbrella's named_insured is the client entity shown as "Insured".
- EQUIPMENT BREAKDOWN / BOILER & MACHINERY CLASSIFICATION: A standalone Equipment Breakdown or Boiler & Machinery policy is NOT workers compensation, NOT property, and NOT inland marine — it goes in the "equipment_breakdown" slot. Telltale signs of an EB / B&M quote: the Coverage Part declaration is titled "EQUIPMENT BREAKDOWN PROTECTION DECLARATIONS", "EnergyMax 21", "BOILER AND MACHINERY", or "EQUIPMENT BREAKDOWN COVERAGE FORM"; form numbers begin with "EB ", "BM ", "MB ", or "EBP "; the insuring company is "The Phoenix Insurance Company" (Travelers' B&M company, PHX abbreviation), "Hartford Steam Boiler" (HSB), "FM Global", "Mutual Boiler Re", or similar. Typical limits include "Total Limit per Breakdown", "Property Damage" (often shown as INCLUDED), "Business Income Coverage Extension" with a coinsurance/months indicator ("1/6" = 2-month BI), "Spoilage", "Hazardous Substances", "Data Restoration", "Service Interruption". CRITICAL: do not let a low premium (e.g., $666), a "Provisional Premium / Due at Inception / Due at Each Anniversary" payment schedule, or an admitted-market-sounding carrier name push you into the workers_comp bucket — EB policies routinely have small premiums and use audit-style anniversary billing, but they are NEVER workers comp. If the policy mentions Workers Compensation Statutory limits or Employers Liability (EL — Each Accident / Disease Policy Limit / Disease Each Employee), it is workers_comp; otherwise if the dec page says Equipment Breakdown / Boiler & Machinery / EnergyMax, it is equipment_breakdown.
- Only include coverage sections that appear in the documents
- Extract EVERY form number and endorsement exactly as written
- Include form dates (e.g., "06/07" in "CP 00 10 06/07")
- For total_premium: This MUST be the all-in out-the-door number — the HIGHEST total shown on the quote. Look for "Total Cost of Policy", "Total Package Cost", "Total Policy Cost", "Total Policy Premium", "Total Due", "Grand Total", "Total Amount Due", "Total Estimated Cost", or any final total line. It includes base premium + broker fees + surplus lines tax + stamping fee + fire marshal tax + inspection fees + FSLSO fees + EMPA surcharge + any other taxes/fees/surcharges. ALWAYS use the HIGHEST total amount shown — this includes broker fees. If no single total line exists, calculate total_premium = premium + taxes_fees. CRITICAL: total_premium must ALWAYS be >= premium. If the quote shows separate line items for taxes and fees, ADD them ALL (including broker fees) to the base premium to get total_premium. For example if GL premium is $8,874, broker fee is $250, surplus lines tax is $430.39, and stamping fee is $3.55, then total_premium = $8,874 + $250 + $430.39 + $3.55 = $9,557.94. NEVER use the base premium as total_premium when taxes/fees exist. PREFERRED: If the quote prints a "Total Cost of Policy" line that includes broker fee, use that EXACT number (with cents) as total_premium. DOUBLE-CHECK: After extracting premium and total_premium, verify that total_premium = premium + ALL individual tax/fee line items (including broker fee). If your calculated total doesn't match the document's stated total, use the document's stated total number — always the HIGHEST one.
- For GL policies that include BOTH General Liability AND Liquor Liability in a single package: The "premium" field should be the combined package premium (GL + Liquor), and "total_premium" should be the Total Package Cost (premium + broker fee + surplus lines tax + stamping fee + all other fees). CRITICAL: Use the EXACT dollar amount printed on the "Total Package Cost" or "Total Cost" line - do NOT manually sum individual line items, as you may miss fees or introduce rounding errors. For example, if the quote shows Total General Liability Premium: $61,899, Total Liquor Liability Premium: $2,200, Total Package Premium: $64,099, Broker Fee: $2,500, Surplus Lines Tax: $3,108.80, Stamping Fee: $25.64, Total Package Cost: $69,733.44 - then premium=64099 and total_premium=69733.44. ALWAYS preserve cents.
- For GL gl_deductible: Extract the per-occurrence deductible if one exists. Look for "Deductible Per Occurrence", "Deductible Liability", "$X,000 Deductible Per Occurrence Including Loss Adjustment Expense", or similar. Include the full description (e.g., "$5,000 Per Occurrence Including Loss Adjustment Expense"). If no GL deductible, set to "$0" or "None".
- For GL defense_basis: Look for "Defense Basis" or whether defense costs are "In Addition to Limits" or "Within Limits of Liability".
- For GL schedule_of_classes: Extract the exposure schedule. This may be location-based OR class-code-based. For class-code-based quotes (like AmTrust), extract each class code entry with: class_code (e.g., "45190"), classification/description, rate (e.g., "9.964" per $100), exposure amount (e.g., "$8,748,612"), and exposure_basis (e.g., "Gross Sales", "Per Acre", "Area", "Liquor Sales", "FLAT"). For location-based quotes, include address, brand_dba, classification, exposure, and premium. Include vacant land, restaurants, liquor, sundry, hired auto, loss control, and all non-hotel entries. Include ALL exposure classes for each location (e.g., Hotel/Motel, Restaurant, Liquor Liability as separate rows). CRITICAL: Always capture the actual dollar amount for exposure (e.g., $8,748,612 not just "Gross Sales"). The exposure_basis describes what the number represents (Gross Sales, Revenue, Area, etc.)
- GL DESIGNATED PREMISES LOCATIONS: If the GL quote includes a form like CG 21 44, CG2144, NXLL110, or any "Limitation of Coverage to Designated Premises" form, extract EVERY location listed in that form. These are ALL the locations covered under the GL policy. Do TWO things: (1) Add each address as a separate schedule_of_classes entry with its full address. (2) Also populate the "designated_premises" array with each full address string exactly as written (e.g., "4285 Highway 51, LaPlace, LA 70068"). The designated_premises array is the AUTHORITATIVE list of GL covered locations. CRITICAL: The CG2144/NXLL110 form typically lists addresses in a numbered format like "1) 4285 Highway 51, LaPlace, LA 70068" followed by "2) 4281 Highway 51..." etc. Extract ALL numbered addresses, not just the first few. There may be 8 or more addresses. Also look for addresses that may appear with labels like "Office:" or "Hotels:" before the numbered list. Extract those too. If the form text is split across multiple pages, combine all addresses from all pages.
- ALWAYS preserve cents in premium amounts (e.g., $60,513.35 not $60,513)
- Mark excluded coverages explicitly
- For Property tiv: Extract the Total Insured Value (TIV) from the property quote or SOV. Look for "Total Insured Value", "TIV", "Total Values", or the sum total on the Schedule of Values. This should be the total of Building + Contents/BPP + Business Income/Rents across all locations. For example if the SOV shows Building Total $42,800,000 + Contents Total $7,700,000 + BI/Rents Total $5,550,000 = TIV $56,390,000. Use the actual SOV/quote total, NOT the per-location coverage limits. TOWER HILL / VANTAGE RISK SPECIFIC: For Tower Hill property quotes, the overall Total Insured Value does NOT appear as a single labeled line. Instead, you MUST sum the "Limit" column across ALL Bldg# rows in the "PREMISES AND BUILDINGS" section. For a single-location Tower Hill quote with one Bldg# that has Building Limit $15,080,000 and Business Personal Property Limit $1,500,000, property.tiv = 16580000. NEVER leave property.tiv at 0 when a Tower Hill Bldg# table is present.
- For locations: Extract ALL property locations. For each location, set "name" to the hotel/property name (e.g., "Hacienda Hotel", "Hampton Inn") and "tiv" to the Total Insured Value for that specific location. For single-location quotes, use the "Account Name", "Applicant", or "Named Insured" as the location name, and the total TIV from the quote (e.g., "Total Insured Values: $4,660,000") as the location tiv. Always extract tiv as a number (no $ or commas).
- TOWER HILL / VANTAGE RISK PROPERTY QUOTES - CRITICAL EXTRACTION PROCEDURE: Tower Hill Insurance Group underwrites on behalf of Vantage Risk Specialty Insurance Company. Their property quotes do NOT use the header "Schedule of Locations" or "Schedule of Values". Instead, locate the section whose heading reads exactly "PREMISES AND BUILDINGS" (may appear as "PREMISES  AND  BUILDINGS" with double spaces). Under that heading you will see (in order): (a) a few "Coverage for All Premises" rows (Employee Dishonesty, Forgery - SKIP these, they are policy-wide limits, not locations), then (b) one or more centered sub-headings of the form "Location 1", "Location 2", etc. Under each "Location N" heading the street address appears on line 1 and "CITY, ST ZIP" appears on line 2. Immediately below is a small table with column headers "Bldg#", "Building Description", and "Limit". Each Bldg# row in that table has the FULL property address in "Building Description" and a dollar "Limit" value (typically one row for Building limit and one for Business Personal Property / BPP). To extract this correctly:
- TOWER HILL PER-PREMISE POLICY COVERAGES AND ADDITIONAL COVERAGES INCLUDED: (1) From the "PREMISES AND BUILDINGS" page, under each "Location N" heading, extract the Bldg# table rows for Building and Business Personal Property into property.limits[]. (2) The "Business Income with Extra Expense Coverage" row (often shown as "- 1/6" meaning a 2-month period) MUST be extracted as an entry in property.limits[] with description "Business Income" and the exact dollar value shown - this is required so TIV sums Building + BPP + Business Income. (3) All OTHER per-premise "Policy Coverages" rows (Ordinance or Law A, Ordinance or Law B/C, Valuable Papers, Accounts Receivable, Debris Removal, Pollutant Removal and Clean Up, Water Backup and Sump Overflow, Outdoor Signs, Fire Department Service Charge, etc.) go into property.additional_coverages[] with the exact description and limit. (4) A separate page titled "Additional Coverages Included" lists the Tower Hill form-included coverages (often 15 to 25 line items) - pass through EVERY line on that page into property.additional_coverages[] exactly as written, with the description and any limit shown. (5) NEVER put Southlake or GL-only optional-coverage packages (Breach Response, EPLI, Enviro Pack, Workplace Violence, Hired and Non-Owned Auto) into property.additional_coverages[] - those are GL coverages and belong only in general_liability.additional_coverages[].
    1. For locations[N].name: If the quote shows a hotel/DBA name (e.g., "Hilton Garden Inn Winter Park"), use that; otherwise use the corporate entity or franchise flag. Do NOT default to the LLC name when a franchise DBA is available.
    2. For locations[N].address / city / state / zip: Parse the two lines under the "Location N" heading - line 1 = street address, line 2 = "CITY, ST ZIP" (split on the comma and the last space). You may also confirm with the "Building Description" column.
    3. For locations[N].tiv: Sum the "Limit" column across ALL Bldg# rows that belong to this Location N (typically Building + BPP). Example: if Bldg# 1 shows Building $15,080,000 and BPP $1,500,000, locations[0].tiv = 16580000.
    4. For coverages.property.tiv at the policy level: Sum the limits across EVERY Bldg# row under EVERY Location N (this equals the total insured value for the property policy). For a single-location Tower Hill quote, this equals locations[0].tiv.
    5. NEVER emit a location whose name/address comes from the Insured LLC when the LLC name contains a street that does NOT match the PREMISES AND BUILDINGS address. The property-schedule address wins over the LLC name.
- LLC/ENTITY NAME IS NOT THE PROPERTY ADDRESS: The Insured / Named Insured is often an LLC whose legal name contains a street address that is DIFFERENT from the actual insured property (e.g., "1345 Lee Rd LLC" owning a hotel at 1275 Lee Rd). NEVER copy the LLC name or any address embedded in the LLC name into locations[].address. Always use the address from the property schedule / PREMISES AND BUILDINGS / Building Description / Schedule of Locations section. If the only address you can find IS the one inside the LLC name, leave the location address empty rather than guess.
- REJECT PHANTOM LOCATION PHRASES: Do NOT create a location entry from generic phrases like "See attached for Schedule of Locations", "Per Schedule", "See SOV", "Various", "TBD", "Pending", or any similar placeholder language. Only emit a location when you have an actual street address or hotel/property name from the quote.
- LOCATIONS FROM SOV - AUTHORITATIVE SOURCE: When a Statement of Values (SOV) Excel file is provided (look for FILE (Excel): markers with "SOV" in the filename), treat it as the AUTHORITATIVE source for the locations[] array. Include EVERY distinct row from the SOV as a location, regardless of which named insured owns that row. The SOV commonly contains rows owned by the primary named insured AND by secondary named insureds (e.g., Premier Hotels LLC, Maruti Hospitality Inc, Milan Properties Inc) - ALL of them are valid locations on this placement. Do NOT filter SOV rows by the primary named insured's LLC name. Deduplicate only when two rows share the same street address (multi-building rows at the same address collapse to ONE location; set tiv = sum of building limits for that address). For each SOV location: name = DBA column (e.g., "Quality Inn & Suites Universal", "Express by Marriott"), address = Address column, city/state/zip = the respective columns. If a location appears in BOTH the SOV and a GL premises schedule, the SOV row's DBA name wins for the location name.
- For Property: ALWAYS include Flood and Earthquake rows even if excluded
- For Property deductibles: Do NOT extract deductibles for perils marked "NOT COVERED" in the sublimits. If Named Windstorm sublimit says "NOT COVERED", omit the Named Storm/Named Windstorm deductible entirely. Only extract deductibles for perils that actually have coverage on this specific policy.
- For Property additional_coverages (sublimits/extensions): This section is MANDATORY. Extract ALL sublimits of liability, also called extensions of coverage or additional coverages. Common property sublimits include: Flood, Earthquake, Equipment Breakdown, Ordinance or Law, Spoilage, Business Income Extended Period, Sign Coverage, Accounts Receivable, Valuable Papers, Fine Arts, Newly Acquired Property, Transit, Debris Removal, Pollutant Cleanup, Utility Services, Green Building, Sewer/Drain Backup, Water Damage, Mold/Fungi, and any other sublimit or extension listed in the quote. Include the limit and deductible for each.
- For Property forms_endorsements: This section is MANDATORY. Extract EVERY policy form and endorsement listed in the property quote. Include the exact form number (e.g., CP 00 10 06/07, PR 001, PR 902, SSPN-018, LMA 5401, NMA1191) and description. These are typically listed under "Endorsements/Additional Endorsements" or "Forms Schedule" - may span MULTIPLE PAGES. Extract ALL items (a through z, aa through zz, etc.). Do NOT skip this section even if the list is long (50+ forms is normal for property).
- For General Liability forms_endorsements: This section is MANDATORY. Extract EVERY form and endorsement listed under "PRIMARY GENERAL LIABILITY FORMS & ENDORSEMENTS" or similar GL-specific forms schedule. These forms have form numbers starting with CG, AD, AI, DE, JA, IL (liability-specific), etc. Do NOT copy property forms (CP, MS PR, HSIC SP, HSIC PR, MS DEC, MS EBC) into the GL section. Each coverage type must have ONLY its own forms.
- For Umbrella/Excess forms_endorsements: This section is MANDATORY and must be EXHAUSTIVE. Extract EVERY row of the umbrella/excess quote's "Forms", "Forms Schedule" or "Schedule of Forms and Endorsements" list - every exclusion, every condition, every notice, every jacket form - in the order listed, including rows whose description wraps onto a second line (join the wrapped text into one description). Never stop early and never summarize; 30-45 rows is normal for an excess quote. Every EXCLUSION row is critical (Assault or Battery, Sexual Misconduct, Total Firearms, Sublimits or Reduced Limits in Underlying Insurance, Communicable Disease, Punitive Damages, Care Custody or Control, Cyber/Data, PFAS, etc.). If the umbrella quote shares a forms schedule with GL (common with Admiral), extract the umbrella-specific forms. Do NOT copy property forms into the umbrella section.
- FORMS SEPARATION RULE: Each coverage's forms_endorsements array must contain ONLY forms from that specific coverage's quote document. Property forms (CP, PR, MS PR, HSIC SP, HSIC PR, SSPN, LMA, NMA, 6133x forms) go ONLY in the property section. Houston Specialty EXCESS forms (HSIC CX ES ..., HSIC EX DS ..., CX 21 ..., CX 00 01) are UMBRELLA forms and go in the umbrella section. GL forms (CG, AD, AI, DE, JA forms) go ONLY in the general_liability section. Umbrella/excess forms (SCX, NXLL, CSXC forms) go ONLY in the umbrella section. EPLI forms (BR, EMD, EMO, EGD, PN forms) go ONLY in the epli section. Crime forms should contain ONLY crime/fidelity-specific forms (e.g., CR, bond, fidelity forms) — do NOT copy property, GL, umbrella, or EPLI forms into the crime section. When a single carrier (e.g., Coalition) provides both EPLI and Crime, extract separate forms for each — crime gets only crime-specific endorsements, EPLI gets only EPLI endorsements. Shared policy jacket forms (IL, EMN, EMJ) should go in the primary coverage only, not duplicated across both.
- For General Liability limits: Extract ALL liability limits listed on the quote, not just the standard 6 CGL limits. Many hotel GL policies include additional limits for Employee Benefits (Each Claim and Aggregate), Sexual Abuse (Each Act and Aggregate), Hired & Non-Owned Auto, Assault & Battery (Each Event and Aggregate), and Liquor Liability (Each Common Cause and Aggregate) when liquor is quoted on the same policy. Include EVERY one of those limit line items in the "limits" array. Also extract the ACTUAL dollar amounts from the quote - do not use defaults like $100,000 for Damage to Rented Premises or $5,000 for Medical Payments if the quote shows different amounts.
- For General Liability "limits" versus "additional_coverages": "limits" holds the liability limits above and nothing else. A separately listed coverage extension or coverage part that carries its own limit - for example Premises Pollution, Contractor's Pollution, Professional Liability, Business Interruption and Extra Expense, Workplace Violence and the items listed under it (Crisis Management, Funeral Assistance, Medical Expenses and similar), Innkeepers Liability, Breach Response - goes in "additional_coverages", one row per line the quote prints, each with its limit and its deductible, and is NOT repeated in "limits". A part the quote marks Not Covered goes in "additional_coverages" with limit "Not Covered".
- For General Liability "deductibles": list EVERY deductible, retention or waiting period the quote prints for the coverages on this policy, one row each, naming the coverage it applies to: the general liability BI/PD deductible, liquor liability, employee benefits, assault & battery, abuse, hired & non-owned auto, pollution, workplace violence, the business interruption waiting period, and any other. Copy the amount with its basis as printed (for example "$2,500 Per Occurrence", "$2,500 Each Common Cause", "$5K Each Employee", "3 days"). "gl_deductible" stays the single general liability per-occurrence line. When the quote prints only that one deductible, "deductibles" has that one row. Leave out a line whose deductible is printed as "Not Covered" or "Excluded": that coverage part was not bought, so it has no deductible.
- For Commercial Auto "deductibles": list every deductible the quote prints. Where it shows them per vehicle, write one row per vehicle and coverage ("Vehicle 1 - Comprehensive", "Vehicle 1 - Collision"), numbered as the quote numbers its vehicles, plus any policy-level deductible (for example Personal Injury Protection). Put the same comprehensive and collision deductible on that vehicle's "vehicle_schedule" row.
- For General Liability total_sales and schedule_of_classes exposure: The "total_sales" field must contain the ACTUAL total gross sales figure from the quote's rate basis line. Look for text like "Per $1,000 Gross Sales ($X)" or "Gross Sales: $X" and extract $X as total_sales. Do NOT fabricate or estimate per-class exposure amounts in schedule_of_classes - if the quote does not show individual per-class exposure breakdowns, leave the exposure field empty for each class entry. The total_sales field is the authoritative source for the Information Summary.
- For EPLI / Employment Practices Liability / Management Liability (ProEx): Extract as coverage_type "epli". ProEx Management Liability proposals from carriers like Coalition, Travelers, or Hartford contain EPL coverage. Look for "Employment Practices", "EPL", "EPLI", "Management Liability", or "ProEx" in the document. Extract the carrier name, AM Best rating, premium, surplus lines tax, total_premium (premium + SLT only, no broker fees), defense provisions (Duty to Defend or Non-Duty to Defend), aggregate limit, third-party discrimination/harassment sublimit, additional defense limit, retention per claim, and all sublimits (wage & hour, workplace violence, immigration, WARN Act, biometric, employee privacy). Also extract notable endorsements like "Bodily Injury & Property Damage Exclusion" or "Physical or Sexual Abuse Exclusion" with their coverage detail (e.g., "Yes - absolute language"). CRITICAL: The ProEx/Management Liability PDF is a SEPARATE coverage from General Liability — do NOT merge EPLI data into the GL section.
- EPLI CLAIMS-MADE DATES (ALWAYS extract when EPLI is present): "continuity_date" and "prior_pending_date" from the Declarations — Travelers EPL-2001 ITEM 5 shows "Prior and Pending Proceeding Date:" and "Continuity Date:" lines; capture the FULL text including separate "Claims for Wrongful Employment Practices" and "Claims for Third Party Wrongful Acts" dates. Also "extended_reporting_period" from ITEM 8 "LIABILITY COVERAGE EXTENDED REPORTING PERIOD" — capture the additional premium percentage and additional months (e.g. "75% additional premium / 12 additional months").
- EPLI FORMS PAIRING: Travelers-style declarations list forms in ITEM 11 "FORMS AND ENDORSEMENTS ATTACHED AT ISSUANCE" as semicolon-separated numbers like "LIA-19182-0724" (= form LIA-19182, edition 07-24). Pair EVERY listed number with the endorsement TITLE from the policy body — each attached endorsement shows a centered heading (e.g. "AMEND SETTLEMENT CONDITION ENDORSEMENT") with the form number in that page's footer ("LIA-19182 Ed. 07-24"). Emit {{"form_number": "LIA-19182 07-24", "description": "Amend Settlement Condition Endorsement"}} in epli.forms_endorsements. Never leave descriptions empty when the endorsement pages are present in the document.
- For ALL coverage types subjectivities: This section is CRITICAL. Extract ALL conditions, subjectives, binding requirements, and binding conditions listed in the quote. These are often on a page titled "CONDITIONS & SUBJECTIVES", "BINDING REQUIREMENTS", "BINDING SUBJECTIVITIES", or "BINDING CONDITIONS". Each bullet point or numbered item should be a separate string in the subjectivities array. Include items like: loss control report requirements, certificates of insurance requirements, named insured confirmation, application requirements, ACORD application deadlines, terrorism form requirements, payment of state taxes, inspection/audit contact requirements, and any other conditions the carrier requires before or after binding. Do NOT skip or summarize - extract each condition verbatim as written in the quote.
- For named_insureds: Extract each named insured as an object with "name" and "dba" fields. Do NOT repeat the same entity twice (case-insensitive). If a named insured has a DBA or trade name EXPLICITLY listed in the quote (e.g., "Q Hotels Management LLC DBA Best Western"), split into name="Q Hotels Management LLC" and dba="Best Western". CRITICAL RULES: (1) Only include DBAs that are EXPLICITLY written as "DBA", "d/b/a", or "doing business as" in the documents. (2) Do NOT infer DBAs from hotel brand names, location names, or SOV entries. (3) Do NOT fabricate entity names like "Cajun Lodging LLC" unless that exact name appears in the quote documents. (4) If a named insured appears as "Q HOTEL MANAGEMENT, LLC" in ALL CAPS, extract it exactly as written - the generator will handle proper case formatting. (5) Do NOT create separate named insured entries for each hotel brand - those are locations, not named insureds.
- For additional_named_insureds: CRITICAL - Search ALL pages thoroughly for "Additional Named Insured", "Additional Named Insureds Schedule", "Named Insured Schedule", or similar headings. These are often on a SEPARATE PAGE listing 5-15+ entities (LLCs, management companies with DBAs). You MUST extract EVERY SINGLE entity listed - do NOT stop early or truncate. Count the entities and verify your count matches the document. Each entity is typically an LLC with a DBA hotel brand name (e.g., "PORT PLAZA HOTEL LLC DBA HOME2SUITES BY HILTON"). Extract each one as {{name: "LLC name", dba: "brand name"}}. Do NOT duplicate entities already in named_insureds.
- For additional_insureds: Search for "Additional Insured", "Additional Insured Schedule", or endorsement pages listing additional insureds (franchisors, mortgagees, managers). Extract all of them.
- CRIME COVERAGE: For crime/fidelity bond policies (e.g., Chubb ForeFront Portfolio, Travelers Crime), extract ALL insuring clauses with their individual limits and retentions. Common insuring clauses include: Employee Theft, Forgery or Alteration, Inside the Premises (Theft of Money & Securities), Inside the Premises (Robbery/Safe Burglary), Outside the Premises, Computer and Funds Transfer Fraud, Money Orders and Counterfeit Money, Social Engineering Fraud. Also extract all endorsements from the forms schedule. If the policy is claims-made, note the retroactive date.
- HOTELBOUND PROPERTY LIMITS RULE: HotelBound / RT Specialty Quotation Memorandum quotes use a SHARED PROGRAM LIMIT structure. The ONLY coverage limit is the "Overall Program Limit of Liability any one Occurrence" shown in the RISK DETAILS section (e.g., $20,075,000). The Building Value, BPP Value, and BI Value shown on the SOV table (Schedule of Values or "Cost Break Out By Location") are INSURED VALUES (TIV components), NOT coverage limits. Do NOT extract Bldg Value/BPP Value/BI Value as entries in the property.limits[] array. The property.limits[] array for HotelBound quotes should contain ONLY: (1) the Overall Program Limit, and (2) Business Income = "Actual Loss Sustained" (from the VALUATION section). Put the per-building TIV breakdown in coverage_by_location, not in the limits array.
- HOTELBOUND FORMS SEPARATION RULE: The "Quotation Memorandum" ATTACHMENTS section and the "important coverage limitations" bullet list (Late Notice, Roof/Roof Covering, Cosmetic Damage Exclusion, HVAC Equipment exclusion, Vacancy Clause, Property Cyber and Data Endorsement, Electronic Data Endorsement, Pre-Existing Damage Exclusion, Communicable Disease Endorsement, Marijuana Exclusion, Wind Driven Elements Limitation, War Risk and Terrorist Exclusion, Fungus/Wet Rot/Dry Rot, Asbestos Exclusion, Extortion and Ransomware, Digital Assets and Operations, etc.) are ALL PROPERTY forms — they belong ONLY in property.forms_endorsements. Do NOT copy these into umbrella.forms_endorsements, general_liability.forms_endorsements, or any other coverage section. The HotelBound HB-prefixed attachments (HB Evidence of Coverage, HB Shared Limits Disclosure, HB Claim Reporting Sheet, HB Manuscript, HB Terrorism Endorsement, HB Aggregate Layer Disclosure Endorsement, HB Scheduled Limits Per Location Subject to Margin Clause, HB Equipment Breakdown Endorsement, HB Schedule of Carriers with Terrorism) are ALL property-only — they describe the HotelBound property program structure and never apply to umbrella/excess liability. When a HotelBound property quote and a separate excess liability quote (e.g., Great Point Insurance / Paramount Real Estate Group / StarStone / Navigators) are uploaded together, extract umbrella.forms_endorsements ONLY from the excess liability quote's own forms/endorsements list (e.g., "Following Form Excess Liability Insurance Policy", "Abuse or Molestation Exclusion", "Anti Stacking of Limits Condition", "Communicable Diseases Exclusion", "Employment Related Practices Exclusion", "Fungi or Bacteria Exclusion", "Maritime Liability Exclusion", etc.).
- RT SPECIALTY / LLOYD'S OF LONDON / HOTELBOUND PROPERTY QUOTES: RT Specialty quotes have a two-part format: (1) an RT "Insurance Proposal" cover with a "Cost Summary" table on page 2, and (2) a "Quotation Memorandum" from the actual carrier (Lloyd's via HotelBound / Owners First Association). CRITICAL extraction rules: total_premium MUST be the "Total Policy Cost" value from the RT cover "Cost Summary" table — this is the all-in number the insured actually pays and includes base premium + FL Surplus Lines Tax + FL Stamp Fee + EMPA / Non-Residential Surcharge + Carrier Policy Fee. Example: Property Premium $73,213 + FL SLT $4,188.87 + FL Stamp $50.88 + EMPA $4 + Carrier Policy Fee $11,582 = Total Policy Cost $89,038.75 → total_premium = 89038.75. Do NOT use the Quotation Memorandum "PREMIUM AND FEES" Total (e.g., $84,795) — that's a Lloyd's-side subtotal that omits state surplus lines tax/stamp/EMPA. Set premium = base property premium (e.g., $73,213) and taxes_fees = total_premium − premium. Extract TIV from "RISK DETAILS" section. Extract deductibles from the lettered A/B/C structure (e.g., A=$10K AOP, B=5% TIV per building for Named Windstorm, G=$25K per building for water damage). Extract ALL lettered sublimits A through FF+ from "SCHEDULE OF SUBLIMITS". If Wind/Hail or Named Windstorm says "EXCLUDED", mark as "NOT COVERED" in additional_coverages. Extract WARRANTIES as subjectivities. Extract SUBJECTIVITIES as binding conditions. The SOV page (Schedule of Values) contains per-location breakdowns with LID, address, year built, construction, stories, units, sprinklered status, gross sq ft, building value, BPP value, BI value, and TIV — use this for coverage_by_location. For HotelBound quotes with MORE THAN ONE LOCATION, the "Cost Break Out By Location" table near the back is the authoritative source for per-location Agg Premium, Premium, Fee, Bldg Value, BPP Value, BI Value, and TIV — emit one entry per LID in coverage_by_location and one location in the locations[] array per LID. Set carrier_admitted to false (Lloyd's is non-admitted/surplus lines).
- LAYERED PROPERTY PROGRAMS: When a property quote contains multiple carriers in a layered/shared program (e.g., Lexington primary + Kinsale excess + Gotham/Coaction excess), extract EACH layer separately. Use "property" for the primary layer, "excess_property" for the first excess layer, and "excess_property_2" for the second excess layer. Each layer has its own carrier, premium, limits, deductibles, forms, subjectivities, and coinsurance. The layer_description should show the attachment point (e.g., "$10,000,000 xs $10,000,000"). Look for terms like "Excess", "xs", "excess of", or "Per Schedule" to identify excess layers. Common excess property carriers include Kinsale, Gotham (via Coaction), and others.
- COINSURANCE & VALUATION: For ALL property layers (primary and excess), extract the coinsurance percentage for Building, Business Income, and BPP. Also extract the Monthly Limitation for Business Income (e.g., "1/4 Monthly", "1/3 Monthly"). This is a CRITICAL field that must ALWAYS be included in property quotes. Look for "Coinsurance", "Monthly Limitation", "Coinsurance & Valuation" sections. If coinsurance is waived or 0%, still include it as "0%". Also extract the valuation basis (Replacement Cost, Actual Cash Value, Agreed Value).
- UMBRELLA/EXCESS LAYERS: When multiple umbrella/excess liability quotes are provided (e.g., separate PDFs for different layers), extract EACH layer as a separate coverage entry. Use "umbrella" for the primary excess layer, "umbrella_layer_2" for the second excess layer ($XM xs $XM), and "umbrella_layer_3" for the third excess layer ($XM xs $XM). Each layer has its own carrier, premium, limits, forms, and subjectivities. The tower_structure field should show that layer's position. Look for "Controlling Underlying" or "Schedule of Underlying" to determine the layer position. If a quote says it sits excess of another carrier's layer, it is a higher layer.
- EXCESS LAYER COUNTING (MANDATORY): Before finalizing your output, COUNT the distinct excess/umbrella PDFs in the document set. Each separate PDF with its own carrier for "Excess Liability", "Commercial Excess Liability", "Excess Umbrella", or "XS Liability" is a SEPARATE layer. If N such PDFs exist, your output MUST contain exactly N layer entries: 1 PDF = umbrella only; 2 PDFs = umbrella + umbrella_layer_2; 3 PDFs = umbrella + umbrella_layer_2 + umbrella_layer_3. NEVER merge two separate excess PDFs into one layer. NEVER drop a layer because you cannot determine the attachment point — if unsure, place it at the next open layer slot and mark tower_structure as "position uncertain". The attachment order from lowest to highest is determined by the "xs $X" or "excess of $X" amount shown on each quote (e.g., "$5M x P" = primary = umbrella; "$5M x $5M" = second layer; "$5M x $10M" = third layer).
- CRITICAL DISTINCTION - EXCESS LIABILITY vs EXCESS PROPERTY: "Excess Liability" is NOT the same as "Excess Property". If a quote says "Excess Liability", "Excess Liability Quotation", or "XS Liability" and its Schedule of Underlying Insurance references an Umbrella or General Liability policy, it is an UMBRELLA/EXCESS LIABILITY layer - use "umbrella" or "umbrella_layer_2" or "umbrella_layer_3". Do NOT classify it as "property" or "excess_property". Excess Property layers sit excess of a primary PROPERTY policy and cover physical damage to buildings/contents. Excess Liability layers sit excess of an Umbrella or GL policy and cover bodily injury/property damage liability claims. If the underlying schedule shows an umbrella or GL carrier, it is ALWAYS an excess liability layer, never excess property.
- SAME CARRIER FOR GL AND EXCESS: When the SAME carrier (e.g., Admiral Insurance Company) provides BOTH a General Liability quote AND an Excess Liability/Umbrella quote in separate PDF files, these MUST be extracted as SEPARATE coverage entries. Extract the GL quote under "general_liability" and the Excess Liability quote under "umbrella". Do NOT merge or combine them into one entry just because they share a carrier name. Look at the coverage type stated on each document ("Coverage: Excess Liability" vs "Coverage: General Liability") and the document title ("Commercial Excess Liability Quote" vs "Commercial General Liability Quote") to distinguish them.
- EXCESS TOWER FILENAME HINTS: When excess/umbrella PDFs have sparse body text (scanned pages) but the FILENAME contains shorthand like "5x5", "5 x 10", "5xP", "5 x P", "10 x 5", "5M x 10M", etc., USE the filename to determine the attachment point and emit the appropriate excess layer. Shorthand decoder: first number is the LIMIT, second value after "x" is the ATTACH point. "xP" or "x P" or "x Primary" = primary excess (coverage key = umbrella). "x5" or "5x5" or "x $5M" = sits above $5M (coverage key = umbrella_layer_2, attach = $5M). "x10" or "5x10" or "x $10M" = sits above $10M (coverage key = umbrella_layer_3, attach = $10M). Example: filename "Ascot 5x10 Excess Liability Quote" with scanned body emits umbrella_layer_3 with carrier = Ascot Specialty Insurance Company, each_occurrence = $5,000,000, aggregate = $5,000,000, attach_point = $10,000,000, even if limits fields on page 1 are blank. Extract the premium/fees from readable pages. Do this ONLY when body text does not contradict the filename inference.
- MULTI-OPTION EXCESS QUOTES: Some excess liability quotes present multiple limit options in columns (e.g., $1M/$2M/$3M Each Loss Event with different premiums for each). Extract the HIGHEST limit option as the primary "umbrella" entry. If the user needs a different option, they can adjust in the editor.
- COMPETING QUOTES (MULTIPLE CARRIERS FOR SAME COVERAGE): When documents contain quotes from DIFFERENT carriers for the SAME line of coverage (e.g., Starr Property quote AND Markel Property quote in separate PDFs), extract EACH as a separate coverage entry. Use the base key for the first (e.g., "property") and "_alt_1", "_alt_2" suffixes for additional competing quotes (e.g., "property_alt_1", "general_liability_alt_1"). Do NOT discard any carrier's quote. Do NOT confuse competing quotes with layered programs - layered programs have excess/xs relationships, while competing quotes are independent quotes at the same attachment point from different carriers.
- PROPERTY WARRANTS & POLICY ATTACHMENTS: For property quotes, extract any "Warrants" section (conditions the insured must maintain, with consequences for non-compliance such as specific causes of loss being excluded). Common warrants include: no aluminum wiring, heat maintained at 55 degrees, automatic sprinkler system maintained. Extract each as {{"condition": "...", "consequence": "..."}}. Also extract the "Policy Attachments" or "Endorsement Schedule" list from the Remarks section — these are the titles of endorsements attached to the property policy (e.g., Appraisal Clause Amendment, Asbestos Exclusion, Scheduled Limit of Liability). Store in "policy_attachments" as a simple string array. Do NOT confuse policy attachments with forms_endorsements — policy attachments are summary titles from the Remarks section, while forms_endorsements are the full ISO/carrier form numbers with descriptions.

DOCUMENT TEXT:
{document_text}"""


async def extract_and_structure_data(file_paths: list[str]) -> dict:
    """
    Extract text from all uploaded documents and use GPT to structure
    the data into a standardized format for proposal generation.

    Uses smart page-level extraction for PDFs to prioritize quote
    summary pages over forms/endorsements boilerplate.
    """
    # Step 1: Extract text from all documents using smart extraction
    all_text = []
    _per_file_texts = []  # for the printed-premium reconciliation (premium_reconcile.py)
    for fp in file_paths:
        fname = Path(fp).name
        text = extract_document_smart(fp)
        if text:
            _per_file_texts.append({"filename": fname, "text": text})
            all_text.append(f"\n{'='*60}\nFILE: {fname}\n{'='*60}\n{text}")
            logger.info(f"Smart extraction from {fname}: {len(text)} chars")
        else:
            logger.warning(f"No text extracted from: {fname}")

    if not all_text:
        return {"error": "Could not extract text from any uploaded documents."}

    combined_text = "\n".join(all_text)

    # Final safety truncation (should rarely be needed with smart extraction)
    max_chars = 300000
    if len(combined_text) > max_chars:
        logger.warning(f"Combined text truncated from {len(combined_text)} to {max_chars} chars")
        combined_text = combined_text[:max_chars]

    logger.info(f"Sending {len(combined_text)} chars to GPT for extraction")

    # Step 2: Send to GPT for structured extraction
    try:
        response = _get_openai_client().chat.completions.create(
            model=GPT_MODEL,
            messages=[
                {"role": "system", "content": EXTRACTION_SYSTEM_PROMPT},
                {"role": "user", "content": EXTRACTION_USER_PROMPT.format(document_text=combined_text)}
            ],
            response_format={"type": "json_object"},
            max_completion_tokens=32000
        )

        result_text = response.choices[0].message.content
        finish_reason = response.choices[0].finish_reason
        logger.info(f"GPT response: {len(result_text)} chars, finish_reason={finish_reason}")

        if finish_reason == "length":
            logger.warning("GPT response was truncated (hit max_tokens). Attempting to parse partial JSON.")

        data = json.loads(result_text)
        
        # Normalize coverages: GPT sometimes returns a list instead of dict
        covs = data.get("coverages", {})
        if isinstance(covs, list):
            normalized = {}
            for item in covs:
                if isinstance(item, dict):
                    cov_type = item.get("coverage_type", item.get("type", "unknown"))
                    if cov_type not in normalized:
                        normalized[cov_type] = item
                    else:
                        # Competing quote - find next available alt slot
                        for alt_n in range(1, 5):
                            alt_key = f"{cov_type}_alt_{alt_n}"
                            if alt_key not in normalized:
                                normalized[alt_key] = item
                                logger.info(f"Competing quote: {cov_type} already exists, stored as {alt_key}")
                                break
            data["coverages"] = normalized
            logger.info(f"Normalized coverages from list ({len(covs)} items) to dict ({list(normalized.keys())})")
        elif not isinstance(covs, dict):
            data["coverages"] = {}
        
        # Also fix individual coverage values that are lists instead of dicts
        covs = data.get("coverages", {})
        if isinstance(covs, dict):
            for key, val in list(covs.items()):
                if isinstance(val, list):
                    if len(val) >= 1 and isinstance(val[0], dict):
                        covs[key] = val[0]
                        logger.info(f"Unwrapped list for coverage '{key}'")
                    else:
                        covs[key] = {}
                elif not isinstance(val, dict):
                    covs[key] = {}
        
        logger.info(f"GPT extraction successful. Coverages found: {list(data.get('coverages', {}).keys())}")

        # POST-PROCESSING: Validate and fix common extraction issues
        
        # Fix 1: Clean up named insureds - remove entries with multiple hotel brand names
        _brand_names = {"marriott", "hilton", "ihg", "wyndham", "best western", "choice",
                       "hampton inn", "hampton", "holiday inn", "holiday inn express",
                       "candlewood", "towneplace", "staybridge", "springhill",
                       "comfort inn", "comfort suites", "quality inn", "sleep inn"}
        raw_named = data.get("named_insureds", [])
        cleaned_named = []
        for ni in raw_named:
            ni_name = ni.get("name", "") if isinstance(ni, dict) else str(ni)
            ni_lower = ni_name.lower()
            brand_count = sum(1 for b in _brand_names if b in ni_lower)
            if brand_count >= 3:
                # This is likely a hallucinated concatenation - try to extract just the entity
                import re as _re_fix
                m = _re_fix.match(r'^(.+?\b(?:LLC|LP|LLP|Inc|Corp)\b)', ni_name, _re_fix.IGNORECASE)
                if m:
                    if isinstance(ni, dict):
                        ni["name"] = m.group(1).strip()
                        ni["dba"] = ""  # Clear the hallucinated DBA
                    else:
                        ni = {"name": m.group(1).strip(), "dba": ""}
                    logger.warning(f"Fixed hallucinated named insured: '{ni_name}' -> '{ni.get('name', ni) if isinstance(ni, dict) else ni}'")
            cleaned_named.append(ni)
        data["named_insureds"] = cleaned_named
        
        # Fix 2: Log GL carrier name (keep original from quote)
        gl_cov = data.get("coverages", {}).get("general_liability", {})
        if gl_cov:
            carrier = gl_cov.get("carrier", "")
            logger.info(f"GL carrier from extraction: '{carrier}'")
        
        # Fix 3: Validate that forms_endorsements is not empty for property and GL
        for cov_key in ["property", "general_liability"]:
            cov = data.get("coverages", {}).get(cov_key, {})
            if cov and not cov.get("forms_endorsements"):
                logger.warning(f"{cov_key} has no forms_endorsements extracted - may need manual review")
        
        # Fix 4: Validate additional_coverages for property
        prop_cov = data.get("coverages", {}).get("property", {})
        if prop_cov and not prop_cov.get("additional_coverages"):
            logger.warning("Property has no additional_coverages (sublimits) extracted - may need manual review")

        # Validate and fix total_premium for each coverage
        def _to_num(val):
            if isinstance(val, (int, float)):
                return float(val)
            if isinstance(val, str):
                try:
                    return float(val.replace(",", "").replace("$", ""))
                except (ValueError, TypeError):
                    return 0.0
            return 0.0

        for key, cov in data.get("coverages", {}).items():
            premium = _to_num(cov.get("premium", 0))
            taxes_fees = _to_num(cov.get("taxes_fees", 0))
            total_premium = _to_num(cov.get("total_premium", 0))
            surplus_lines_tax = _to_num(cov.get("surplus_lines_tax", 0))
            stamping_fee = _to_num(cov.get("stamping_fee", 0))
            tria_premium = _to_num(cov.get("tria_premium", 0))

            # Store cleaned numeric values back
            cov["premium"] = premium
            cov["taxes_fees"] = taxes_fees
            cov["total_premium"] = total_premium

            # Cross-check: for GL, sum schedule_of_classes premiums vs reported premium
            if key == "general_liability" and cov.get("schedule_of_classes"):
                soc_total = 0
                for cls in cov["schedule_of_classes"]:
                    if isinstance(cls, dict):
                        cls_prem = _to_num(cls.get("premium", 0))
                        soc_total += cls_prem
                if soc_total > 0 and premium > 0:
                    diff = abs(soc_total - premium)
                    if diff > 1:  # Allow $1 rounding
                        logger.warning(f"  GL schedule_of_classes premium sum ({soc_total}) != "
                                     f"reported premium ({premium}), diff={diff}")
                        # If the schedule total is closer to total_premium, GPT may have
                        # confused premium with total_premium
                        if abs(soc_total - total_premium) < abs(soc_total - premium) and soc_total < total_premium:
                            logger.info(f"  GL: schedule sum {soc_total} is closer to total_premium {total_premium}, "
                                       f"likely correct extraction")

            # Fallback: if total_premium is less than premium, recalculate
            if total_premium < premium and taxes_fees > 0:
                corrected = premium + taxes_fees
                logger.warning(f"  {key}: total_premium ({total_premium}) < premium ({premium}). "
                             f"Correcting to premium + taxes_fees = {corrected}")
                cov["total_premium"] = corrected
                total_premium = corrected
            elif total_premium == 0 and premium > 0:
                cov["total_premium"] = premium + taxes_fees
                total_premium = cov["total_premium"]
                logger.info(f"  {key}: total_premium was 0, set to premium + taxes_fees = {total_premium}")
            
            # Additional check: if taxes_fees is 0 but total_premium > premium, derive taxes_fees
            if taxes_fees == 0 and total_premium > premium and premium > 0:
                cov["taxes_fees"] = total_premium - premium
                taxes_fees = cov["taxes_fees"]
                logger.info(f"  {key}: derived taxes_fees = {taxes_fees} from total_premium - premium")

            logger.info(f"  {key}: carrier={cov.get('carrier', 'N/A')}, premium={premium}, "
                       f"taxes_fees={taxes_fees}, total_premium={total_premium}")

        # HOTELBOUND / RT SPECIALTY OVERRIDE — runs BEFORE the generic _total_cost_patterns pass.
        # Deterministically parses the RT cover "Cost Summary" so total_premium = all-in Total Policy
        # Cost (incl. FL SLT/stamp/EMPA/carrier policy fee), not the Lloyd's memo subtotal.
        # Also populates coverage_by_location + locations[] from the Cost Break Out By Location table
        # when the HotelBound quote covers more than one location.
        try:
            _hb_applied = _run_hotelbound_pass(data, [{"filename": "combined", "text": combined_text}], combined_text)
            if not _hb_applied:
                _hb_costs = _parse_hotelbound_costs(combined_text)
                _apply_hotelbound_overrides(data, _hb_costs)
        except Exception as _hb_err:
            logger.warning(f"HotelBound override pass failed (non-fatal): {_hb_err}")

        # UNIVERSAL PROPERTY FORMS CLEANUP — strips GL/EPLI/Auto/Liquor/Umbrella/Berkley forms
        # that bled into any property coverage's forms_endorsements from a multi-coverage
        # submission. Idempotent with the HotelBound override above.
        try:
            for _pkey in ("property", "excess_property", "excess_property_2"):
                _pcov = data.get("coverages", {}).get(_pkey)
                if not isinstance(_pcov, dict):
                    continue
                _existing = _pcov.get("forms_endorsements") or []
                if isinstance(_existing, list) and _existing:
                    _cleaned = _clean_property_forms_endorsements(_existing)
                    if len(_cleaned) != len(_existing):
                        logger.info(
                            f"Universal cleanup: {_pkey}.forms_endorsements "
                            f"{len(_existing)} -> {len(_cleaned)} (stripped non-property prefixes)"
                        )
                        _pcov["forms_endorsements"] = _cleaned
        except Exception as _fc_err:
            logger.warning(f"Property forms cleanup failed (non-fatal): {_fc_err}")

        # CRITICAL FIX: Override total_premium with exact values from raw PDF text
        # GPT frequently miscalculates taxes/fees. Scan the raw text for "Total Cost of Policy",
        # "Total Package Cost", etc. and use the exact number from the document.
        _total_cost_patterns = [
            (r'Total\s+Cost\s+of\s+Policy[:\s]*[\$]?\s*([\d,]+(?:\.\d{2})?)', 'Total Cost of Policy'),
            (r'Total\s+Package\s+Cost[:\s]*[\$]?\s*([\d,]+(?:\.\d{2})?)', 'Total Package Cost'),
            (r'Total\s+Policy\s+(?:Cost|Premium)[:\s]*[\$]?\s*([\d,]+(?:\.\d{2})?)', 'Total Policy Cost/Premium'),
            (r'Total\s+Estimated\s+(?:Cost|Premium)[:\s]*[\$]?\s*([\d,]+(?:\.\d{2})?)', 'Total Estimated Cost'),
            (r'Grand\s+Total[:\s]*[\$]?\s*([\d,]+(?:\.\d{2})?)', 'Grand Total'),
        ]
        
        # Extract all total cost values from the raw text
        raw_totals = []
        for pattern, label in _total_cost_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            for m in matches:
                try:
                    val = float(m.replace(',', ''))
                    if val > 1000:  # Ignore trivially small values
                        raw_totals.append((val, label))
                        logger.info(f"  Raw text premium found: {label} = ${val:,.2f}")
                except (ValueError, TypeError):
                    pass
        
        if raw_totals:
            # Match raw totals to coverages by finding the closest match
            for key, cov in data.get("coverages", {}).items():
                gpt_total = _to_num(cov.get("total_premium", 0))
                gpt_premium = _to_num(cov.get("premium", 0))
                if gpt_premium <= 0:
                    continue
                
                # Find the raw total that's closest to GPT's total_premium but >= premium
                best_match = None
                best_diff = float('inf')
                for raw_val, raw_label in raw_totals:
                    # The raw total should be >= the base premium (it includes taxes/fees)
                    if raw_val >= gpt_premium * 0.95:  # Allow 5% tolerance
                        diff = abs(raw_val - gpt_total) if gpt_total > 0 else abs(raw_val - gpt_premium)
                        # Only match if reasonably close (within 20% of premium)
                        if diff < gpt_premium * 0.20 and diff < best_diff:
                            best_match = (raw_val, raw_label)
                            best_diff = diff
                
                if best_match and abs(best_match[0] - gpt_total) > 1:  # Only override if different
                    old_total = gpt_total
                    cov["total_premium"] = best_match[0]
                    # Recalculate taxes_fees from the corrected total
                    if gpt_premium > 0:
                        cov["taxes_fees"] = best_match[0] - gpt_premium
                    logger.warning(f"  PREMIUM OVERRIDE for {key}: GPT total_premium ${old_total:,.2f} "
                                  f"-> raw text '{best_match[1]}' ${best_match[0]:,.2f} "
                                  f"(diff: ${abs(best_match[0] - old_total):,.2f})")

        # Printed-figure reconciliation per quote file (Oct 12 2026) - see premium_reconcile.py
        try:
            from premium_reconcile import run_premium_pass
            run_premium_pass(data, _per_file_texts)
        except Exception as _pr_err:
            logger.warning(f"Premium reconciliation failed (non-fatal): {_pr_err}")

        return data

    except json.JSONDecodeError as e:
        logger.error(f"GPT returned invalid JSON: {e}")
        logger.error(f"Raw response (first 500 chars): {result_text[:500] if 'result_text' in dir() else 'N/A'}")
        return {"error": f"Failed to parse extraction results: {e}"}
    except Exception as e:
        error_str = str(e)
        # Retry on rate limit errors (429)
        if "429" in error_str or "rate_limit" in error_str.lower():
            logger.warning(f"Rate limit hit, waiting 60 seconds and retrying...")
            import asyncio
            await asyncio.sleep(60)
            try:
                response = _get_openai_client().chat.completions.create(
                    model=GPT_MODEL,
                    messages=[
                        {"role": "system", "content": EXTRACTION_SYSTEM_PROMPT},
                        {"role": "user", "content": EXTRACTION_USER_PROMPT.format(document_text=combined_text)}
                    ],
                    response_format={"type": "json_object"},
                    max_completion_tokens=32000
                )
                result_text = response.choices[0].message.content
                data = json.loads(result_text)
                logger.info(f"Retry successful. Coverages found: {list(data.get('coverages', {}).keys())}")
                return data
            except Exception as retry_e:
                logger.error(f"Retry also failed: {retry_e}")
                return {"error": f"AI extraction failed after retry: {retry_e}"}
        logger.error(f"GPT extraction failed: {e}")
        return {"error": f"AI extraction failed: {e}"}


def format_verification_message(data: dict) -> str:
    """
    Format the extracted data into a verification message for the user
    to review before generating the proposal.
    """
    if "error" in data:
        return f"Extraction Error: {data['error']}"

    lines = []
    lines.append("----------------------------------------")
    lines.append("ð EXTRACTED DATA - PLEASE VERIFY")
    lines.append("-----------------------------------------")

    # Client Info
    ci = data.get("client_info", {})
    if ci:
        lines.append("")
        lines.append("-¸ CLIENT INFORMATION")
        lines.append(f"  Named Insured: {ci.get('named_insured', 'N/A')}")
        if ci.get("dba"):
            lines.append(f"  DBA: {ci['dba']}")
        if ci.get("address"):
            lines.append(f"  Address: {ci['address']}")
        if ci.get("effective_date"):
            lines.append(f"  Effective: {ci['effective_date']}")
        if ci.get("expiration_date"):
            lines.append(f"  Expiration: {ci['expiration_date']}")

    # Premium Summary
    coverages = data.get("coverages", {})
    if coverages:
        lines.append("")
        lines.append("-¸ PREMIUM SUMMARY")
        lines.append(f"  {'Coverage':<25} {'Carrier':<20} {'Total Premium':>15}")
        lines.append(f"  {'-'*25} {'-'*20} {'-'*15}")

        grand_total = 0
        coverage_names = {
            "property": "Property",
            "general_liability": "General Liability",
            "umbrella": "Umbrella",
            "workers_comp": "Workers Comp",
            "equipment_breakdown": "Equipment Breakdown",
            "commercial_auto": "Commercial Auto",
            "cyber": "Cyber",
            "epli": "EPLI",
            "flood": "Flood",
            "terrorism": "Terrorism / TRIA",
            "crime": "Crime",
            "inland_marine": "Inland Marine"
        }

        for key, display_name in coverage_names.items():
            cov = coverages.get(key)
            if cov:
                carrier = cov.get("carrier", "N/A")
                total = cov.get("total_premium", 0)
                if not isinstance(total, (int, float)):
                    try:
                        total = float(str(total).replace(",", "").replace("$", ""))
                    except (ValueError, TypeError):
                        total = 0
                admitted = "" if cov.get("carrier_admitted", True) else " (Non-Admitted)"
                lines.append(f"  {display_name:<25} {carrier[:20]:<20} ${total:>12,.0f}")
                if admitted:
                    lines.append(f"  {'':25} {admitted}")
                grand_total += total

        lines.append(f"  {'-'*25} {'-'*20} {'-'*15}")
        lines.append(f"  {'TOTAL':<25} {'':20} ${grand_total:>12,.0f}")

    # Coverage Details
    for key, display_name in [("property", "PROPERTY"), ("general_liability", "GENERAL LIABILITY"),
                               ("umbrella", "UMBRELLA"), ("workers_comp", "WORKERS COMP"),
                               ("equipment_breakdown", "EQUIPMENT BREAKDOWN"),
                               ("commercial_auto", "COMMERCIAL AUTO"), ("cyber", "CYBER"),
                               ("epli", "EPLI"), ("flood", "FLOOD"),
                               ("terrorism", "TERRORISM / TRIA"), ("crime", "CRIME"),
                               ("inland_marine", "INLAND MARINE")]:
        cov = coverages.get(key)
        if not cov:
            continue

        lines.append("")
        lines.append(f"-¸ {display_name}")
        lines.append(f"  Carrier: {cov.get('carrier', 'N/A')}")
        lines.append(f"  AM Best: {cov.get('am_best_rating', 'N/A')}")

        # Limits
        limits = cov.get("limits", [])
        if limits and isinstance(limits, list):
            lines.append("  Limits:")
            for lim in limits:
                if isinstance(lim, dict):
                    lines.append(f"    -¢ {lim.get('description', '')}: {lim.get('limit', '')}")
                elif isinstance(lim, str):
                    lines.append(f"    -¢ {lim}")

        # Deductibles
        deductibles = cov.get("deductibles", [])
        if deductibles and isinstance(deductibles, list):
            lines.append("  Deductibles:")
            for ded in deductibles:
                if isinstance(ded, dict):
                    lines.append(f"    -¢ {ded.get('description', '')}: {ded.get('amount', '')}")
                elif isinstance(ded, str):
                    lines.append(f"    -¢ {ded}")

        # Additional Coverages
        addl = cov.get("additional_coverages", [])
        if addl and isinstance(addl, list):
            lines.append("  Additional Coverages:")
            for ac in addl:
                if isinstance(ac, dict):
                    ded_str = f" (Ded: {ac['deductible']})" if ac.get("deductible") else ""
                    lines.append(f"    -¢ {ac.get('description', '')}: {ac.get('limit', '')}{ded_str}")
                elif isinstance(ac, str):
                    lines.append(f"    -¢ {ac}")

        # Forms count
        forms = cov.get("forms_endorsements", [])
        if forms and isinstance(forms, list):
            lines.append(f"  Forms & Endorsements: {len(forms)} extracted")
            for f in forms[:5]:
                if isinstance(f, dict):
                    lines.append(f"    -¢ {f.get('form_number', '')} - {f.get('description', '')}")
                elif isinstance(f, str):
                    lines.append(f"    -¢ {f}")
            if len(forms) > 5:
                lines.append(f"    ... and {len(forms) - 5} more")

        # Subjectivities / Conditions
        subjs = cov.get("subjectivities", [])
        if subjs and isinstance(subjs, list):
            lines.append(f"  Conditions & Subjectivities: {len(subjs)} items")
            for s in subjs[:5]:
                s_text = s if isinstance(s, str) else str(s)
                # Truncate long items for display
                if len(s_text) > 100:
                    s_text = s_text[:97] + "..."
                lines.append(f"    - {s_text}")
            if len(subjs) > 5:
                lines.append(f"    ... and {len(subjs) - 5} more")

    # Locations
    locations = data.get("locations", [])
    if locations:
        lines.append("")
        lines.append(f"-¸ LOCATIONS: {len(locations)} found")
        for loc in locations[:5]:
            lines.append(f"  {loc.get('number', '?')}. {loc.get('address', '')} {loc.get('city', '')}, {loc.get('state', '')} {loc.get('zip', '')}")
        if len(locations) > 5:
            lines.append(f"  ... and {len(locations) - 5} more")

    # Named Insureds
    named = data.get("named_insureds", [])
    if named:
        lines.append("")
        lines.append(f"-¸ NAMED INSUREDS: {len(named)}")
        for ni in named[:5]:
            lines.append(f"  -¢ {ni}")
        if len(named) > 5:
            lines.append(f"  ... and {len(named) - 5} more")

    lines.append("")
    lines.append("-----------------------------------------")
    lines.append("- ï¸ PLEASE VERIFY ALL DATA ABOVE")
    lines.append("")
    lines.append("Reply with:")
    lines.append("  - /proposal confirm - to generate the proposal")
    lines.append("  -ï¸ Send corrections as a message")
    lines.append("  - /proposal cancel - to cancel")
    lines.append("-----------------------------------------")

    return "\n".join(lines)


async def apply_corrections(data: dict, corrections_text: str) -> dict:
    """Use GPT to apply user corrections to the extracted data."""
    try:
        response = _create_with_room(
            model=GPT_MODEL,
            messages=[
                {"role": "system", "content": "You are an insurance data correction assistant. Apply the user's corrections to the extracted data JSON. Return the corrected JSON object. Only modify the fields mentioned in the corrections, keep everything else the same."},
                {"role": "user", "content": f"Current extracted data:\n{json.dumps(data, indent=2)}\n\nUser corrections:\n{corrections_text}\n\nReturn the corrected JSON:"}
            ],
            response_format={"type": "json_object"},
            max_completion_tokens=32000
        )
        corrected = json.loads(response.choices[0].message.content)
        logger.info("Corrections applied successfully")
        return corrected
    except Exception as e:
        logger.error(f"Failed to apply corrections: {e}")
        return data


class ProposalExtractor:
    """
    Class wrapper around the extraction functions for use by proposal_handler.
    Provides an OOP interface to the module-level extraction functions.
    """

    def extract_pdf_text(self, pdf_path: str) -> str:
        """Extract text from a PDF file using smart extraction."""
        return extract_text_from_pdf_smart(pdf_path)

    def extract_excel_data(self, excel_path: str) -> str:
        """Extract text from an Excel file."""
        return extract_text_from_excel(excel_path)

    def structure_insurance_data(
        self,
        pdf_texts: list[dict],
        excel_data: list[dict],
        client_name: str,
        progress=None,
    ) -> dict:
        """
        Use GPT to structure extracted text into a standardized insurance data format.

        Args:
            pdf_texts: List of dicts with 'filename' and 'text' keys
            excel_data: List of dicts with 'filename' and 'data' keys
            client_name: Name of the client/insured
        """
        # Combine all text sources with FAIR BUDGET ALLOCATION
        # Ensures every file gets represented even when total exceeds max_chars
        max_chars = EXTRACT_MAX_INPUT_CHARS     # was 150,000; see the note at EXTRACT_MAX_INPUT_CHARS
        all_items = []
        for item in pdf_texts:
            header = f"\n{'='*60}\nFILE: {item['filename']}\n{'='*60}\n"
            all_items.append({"header": header, "text": item["text"], "filename": item["filename"]})
        for item in excel_data:
            header = f"\n{'='*60}\nFILE (Excel): {item['filename']}\n{'='*60}\n"
            all_items.append({"header": header, "text": item["data"], "filename": item["filename"]})

        if not all_items:
            return {"error": "No text extracted from any documents."}

        # Calculate total and check if truncation is needed
        total_chars = sum(len(it["header"]) + len(it["text"]) for it in all_items)
        if total_chars > max_chars:
            # Page margins are trimmed before the budget is shared out (Dec 15 2026, Murphco /
            # Progressive: a 6-page auto quote was about 43,000 characters, 40% of it left
            # margin, and its vehicle schedule at the end of the file was cut after the first
            # vehicle). Only the copy the model reads changes; the audits below read each
            # file's text as extracted.
            _raw_items = all_items
            all_items = [dict(it, text=_trim_page_margins(it["text"])) for it in all_items]
            _sq_total = sum(len(it["header"]) + len(it["text"]) for it in all_items)
            logger.info(f"Page margins trimmed: {total_chars} -> {_sq_total} chars")
            total_chars = _sq_total
        else:
            _raw_items = all_items
        if total_chars > max_chars:
            # Fair allocation: give each file a proportional budget, but ensure
            # every file gets at least 20K chars (or its full text if shorter)
            n_files = len(all_items)
            min_per_file = min(20000, max_chars // n_files)
            # First pass: allocate minimum to each, then distribute remainder
            remaining = max_chars
            budgets = []
            for it in all_items:
                full_len = len(it["header"]) + len(it["text"])
                budgets.append(min(full_len, min_per_file))
                remaining -= budgets[-1]
            # Second pass: distribute remaining budget proportionally to files that need more
            needs_more = [(i, len(it["header"]) + len(it["text"]) - budgets[i])
                          for i, it in enumerate(all_items) if len(it["header"]) + len(it["text"]) > budgets[i]]
            if needs_more and remaining > 0:
                total_need = sum(need for _, need in needs_more)
                for i, need in needs_more:
                    extra = int(remaining * need / total_need) if total_need > 0 else 0
                    full_len = len(all_items[i]["header"]) + len(all_items[i]["text"])
                    budgets[i] = min(full_len, budgets[i] + extra)
            
            # Build combined text with per-file budgets
            parts = []
            for i, it in enumerate(all_items):
                text_budget = budgets[i] - len(it["header"])
                truncated_text = it["text"][:max(0, text_budget)]
                parts.append(it["header"] + truncated_text)
                if len(it["text"]) > text_budget:
                    logger.warning(f"File '{it['filename']}' truncated from {len(it['text'])} to {text_budget} chars")
                else:
                    logger.info(f"File '{it['filename']}': {len(it['text'])} chars (full)")
            combined_text = "\n".join(parts)
            logger.info(f"Fair budget allocation: {total_chars} total chars -> {len(combined_text)} chars across {n_files} files")
        else:
            combined_text = "\n".join(it["header"] + it["text"] for it in all_items)
            logger.info(f"All files fit within budget: {total_chars} chars across {len(all_items)} files")
        all_items = _raw_items      # the passes and audits below read each file's text as extracted

        logger.info(f"Sending {len(combined_text)} chars to GPT for extraction")

        try:
            # Room to answer, and a second read when the first runs out (see _main_extraction_reply).
            result_text, finish_reason = _main_extraction_reply(
                [
                    {"role": "system", "content": EXTRACTION_SYSTEM_PROMPT},
                    {
                        "role": "user",
                        "content": EXTRACTION_USER_PROMPT.format(
                            document_text=combined_text
                        ),
                    },
                ],
                what=f"{len(all_items)} file{'s' if len(all_items) != 1 else ''}, {len(combined_text):,} characters sent",
                progress=progress,
            )
            logger.info(f"GPT response: {len(result_text)} chars, finish_reason={finish_reason}")
            if progress:
                try:
                    progress("Checking forms, schedules and premiums against the quotes...")
                except Exception:
                    pass

            data = json.loads(result_text)
            data["client_name"] = client_name
            
            # Normalize coverages: GPT sometimes returns a list instead of dict
            covs = data.get("coverages", {})
            if isinstance(covs, list):
                # Convert list of coverage dicts to keyed dict
                # Handle duplicate coverage types by promoting to _alt_N keys
                normalized = {}
                for item in covs:
                    if isinstance(item, dict):
                        cov_type = item.get("coverage_type", item.get("type", "unknown"))
                        if cov_type not in normalized:
                            normalized[cov_type] = item
                        else:
                            # Competing quote - find next available alt slot
                            for alt_n in range(1, 5):
                                alt_key = f"{cov_type}_alt_{alt_n}"
                                if alt_key not in normalized:
                                    normalized[alt_key] = item
                                    logger.info(f"Competing quote: {cov_type} already exists, stored as {alt_key} (carrier: {item.get('carrier', 'unknown')})")
                                    break
                data["coverages"] = normalized
                covs = normalized
            elif not isinstance(covs, dict):
                data["coverages"] = {}
                covs = data["coverages"]
            
            # Also fix individual coverage values that are lists instead of dicts
            if isinstance(covs, dict):
                for key, val in list(covs.items()):
                    if isinstance(val, list):
                        if len(val) >= 1 and isinstance(val[0], dict):
                            covs[key] = val[0]
                            logger.info(f"Unwrapped list for coverage '{key}'")
                        else:
                            covs[key] = {}
                    elif not isinstance(val, dict):
                        covs[key] = {}
            
            logger.info(
                f"GPT extraction successful. Coverages found: "
                f"{list(covs.keys()) if isinstance(covs, dict) else covs}"
            )

            # Log coverage details
            if isinstance(covs, dict):
                for key, cov in covs.items():
                    if isinstance(cov, dict):
                        logger.info(f"  {key}: carrier={cov.get('carrier', 'N/A')}, premium={cov.get('premium', 0)}, total={cov.get('total_premium', 0)}")

            # ===== UMBRELLA/EXCESS VALIDATION =====
            # Check if combined_text contains excess liability content but no umbrella was extracted
            _has_umbrella = any(k.startswith("umbrella") for k in covs.keys()) if isinstance(covs, dict) else False
            if not _has_umbrella:
                _text_lower = combined_text.lower()
                _excess_indicators = [
                    "excess liability", "commercial excess liability",
                    "xs liability", "excess liability quote",
                    "excess liability quotation", "excess of underlying",
                    "schedule of underlying insurance",
                    "commercial excess liability quote"
                ]
                _has_excess_content = any(ind in _text_lower for ind in _excess_indicators)
                if _has_excess_content:
                    logger.warning("UMBRELLA MISSING: combined_text contains excess liability content but no umbrella coverage was extracted. Attempting targeted re-extraction...")
                    try:
                        # Extract just the excess-related sections
                        _xs_keywords = ["excess liability", "commercial excess", "underlying insurance",
                                        "excess premium", "total excess", "each loss event",
                                        "policy aggregate", "xs quote", "excess quotation"]
                        _xs_text = self._extract_relevant_sections(combined_text, _xs_keywords, context_chars=15000)
                        if len(_xs_text) > 500:
                            _xs_prompt = f"""The main extraction MISSED an Excess Liability / Umbrella coverage that is clearly present in the documents. 
    Extract ONLY the umbrella/excess liability coverage from the text below. Return a JSON object with a single key "umbrella" containing the full coverage data (carrier, premium, total_premium, limits, underlying_insurance, forms_endorsements, etc).
    If the quote shows multiple limit options in columns, extract the HIGHEST limit option.
    The coverage type on this document says "Excess Liability" or "Commercial Excess Liability" - this maps to the "umbrella" key, NOT "general_liability" or "excess_property".

    TEXT:
    {_xs_text}"""
                            _xs_response = _create_with_room(
                                model=GPT_MODEL,
                                messages=[
                                    {"role": "system", "content": "You are an insurance data extraction specialist. Extract the umbrella/excess liability coverage data and return valid JSON."},
                                    {"role": "user", "content": _xs_prompt},
                                ],
                                response_format={"type": "json_object"},
                                max_completion_tokens=8000,
                            )
                            _xs_data = json.loads(_xs_response.choices[0].message.content)
                            if "umbrella" in _xs_data and isinstance(_xs_data["umbrella"], dict):
                                _umb = _xs_data["umbrella"]
                                if _umb.get("carrier") or _umb.get("premium"):
                                    data["coverages"]["umbrella"] = _umb
                                    logger.info(f"UMBRELLA RECOVERED: carrier={_umb.get('carrier', 'N/A')}, premium={_umb.get('premium', 0)}, total={_umb.get('total_premium', 0)}")
                                else:
                                    logger.warning("Umbrella re-extraction returned empty data")
                            else:
                                logger.warning(f"Umbrella re-extraction did not return umbrella key. Keys: {list(_xs_data.keys())}")
                    except Exception as e:
                        logger.error(f"Umbrella re-extraction failed: {e}")
            # An active assailant / deadly weapons protection quote the model filed under
            # Terrorism is moved to its own line before the recovery below looks for it, so
            # that recovery does not re-extract a quote that was read (active_assailant.py).
            try:
                from active_assailant import run_active_assailant_pass
                run_active_assailant_pass(data, [{"filename": it.get("filename", ""), "text": it.get("text", "")}
                                                 for it in all_items])
            except Exception as _aa_err:
                logger.warning(f"Active assailant pass failed (non-fatal): {_aa_err}")
            # ===== PER-FILE COVERAGE RECOVERY (Sep 16 2026) =====
            # Deterministically classify every uploaded quote file by line of coverage
            # and, for any line that has a quote file but came back with no coverage,
            # re-run the SAME full extraction on that one file and merge the result.
            # Born from the Jalabapa seven-file run where the Great Point umbrella and
            # At-Bay cyber quotes were silently dropped. See coverage_recovery.py.
            try:
                from coverage_recovery import run_coverage_recovery

                def _single_file_extract(_ftext, _fname):
                    _hdr = f"\n{'='*60}\nFILE: {_fname}\n{'='*60}\n"
                    _resp = _create_with_room(
                        model=GPT_MODEL,
                        messages=[
                            {"role": "system", "content": EXTRACTION_SYSTEM_PROMPT},
                            {"role": "user", "content": EXTRACTION_USER_PROMPT.format(
                                document_text=_hdr + _ftext[:120000])},
                        ],
                        response_format={"type": "json_object"},
                        max_completion_tokens=32000,
                    )
                    return json.loads(_resp.choices[0].message.content or "{}")

                _rec_items = [{"filename": it.get("filename", ""), "text": it.get("text", "")} for it in all_items]
                _rw = run_coverage_recovery(data, _rec_items, _single_file_extract)
                if _rw:
                    logger.warning(f"Coverage recovery raised {len(_rw)} warning(s)")
                covs = data.get("coverages", {})
            except Exception as _cr_err:
                logger.warning(f"Coverage recovery failed (non-fatal): {_cr_err}")

            # ===== TOWER VALIDATION (MULTI-LAYER EXCESS) =====
            # If the source contains multiple distinct excess PDFs but fewer layers were
            # extracted, re-run a targeted GPT call to recover missing layers.
            try:
                _covs_tv = data.get("coverages", {}) if isinstance(data.get("coverages"), dict) else {}
                _layer_keys = [k for k in _covs_tv.keys() if k == "umbrella" or k.startswith("umbrella_layer_")]
                _layer_count = len(_layer_keys)
                _text_lower_tv = combined_text.lower()
                # Count distinct excess PDFs via FILE: markers
                _file_markers = re.findall(r"file:\s*([^\n]+\.pdf)", _text_lower_tv)
                _excess_file_count = sum(1 for f in _file_markers if any(w in f for w in ("excess", " xs ", "umbrella", "x p", "x $", "x5m", "x10m")))
                # Count distinct attachment points
                _attach_matches = re.findall(r"(?:xs|x\s|excess\s+of)\s*\$?\s*(\d{1,3})\s*m", _text_lower_tv)
                _distinct_attach = set(_attach_matches)
                _expected_layers = max(_excess_file_count, len(_distinct_attach))
                if _expected_layers > _layer_count and _expected_layers >= 2 and _expected_layers <= 5:
                    logger.warning(f"TOWER MISMATCH: expected {_expected_layers} excess layers but only {_layer_count} extracted ({_layer_keys}). Re-running tower extraction.")
                    _tower_kw = ["excess liability", "excess of", "underlying insurance",
                                 "attachment point", "attaching excess", "xs of",
                                 "following form", "each loss event", "policy aggregate",
                                 "ascot", "markel", "endurance", "arch", "scottsdale",
                                 "partnerre", "summit", "alta", "dual", "apollo"]
                    _tower_text = self._extract_relevant_sections(combined_text, _tower_kw, context_chars=25000)
                    if len(_tower_text) > 500:
                        # Parse excess filenames for attach-point shorthand (e.g., "5x10", "5xP") to help GPT recover missing layers
                        _fn_hint_lines = []
                        for _fn in _file_markers:
                            _fn_lower = _fn.lower()
                            if not any(w in _fn_lower for w in ("excess", " xs ", "umbrella", "following form")):
                                continue
                            _m = re.search(r"(\d+)\s*[xX]\s*(P|p|\d+)", _fn.strip())
                            if _m:
                                _lim = _m.group(1); _att = _m.group(2)
                                if _att.lower() == "p":
                                    _fn_hint_lines.append(f"  FILE {_fn.strip()}: limit ${_lim}M attaches PRIMARY (emit as coverage key 'umbrella')")
                                else:
                                    _an = int(_att)
                                    if _an == 5:
                                        _fn_hint_lines.append(f"  FILE {_fn.strip()}: limit ${_lim}M attaches at $5M (emit as coverage key 'umbrella_layer_2')")
                                    elif _an == 10:
                                        _fn_hint_lines.append(f"  FILE {_fn.strip()}: limit ${_lim}M attaches at $10M (emit as coverage key 'umbrella_layer_3')")
                                    else:
                                        _fn_hint_lines.append(f"  FILE {_fn.strip()}: limit ${_lim}M attaches at ${_an}M")
                            else:
                                _fn_hint_lines.append(f"  FILE {_fn.strip()}: (no shorthand detected)")
                        _filename_hints = ("FILENAME HINTS (AUTHORITATIVE for attach points and coverage keys when body pages are scanned/blank):\n" + "\n".join(_fn_hint_lines) + "\n\n") if _fn_hint_lines else ""
                        
                        _tower_prompt = (
                            f"The main extraction found only {_layer_count} excess/umbrella layer(s) but the document set appears to contain {_expected_layers} distinct excess quotes.\n\n"
                            "Extract ALL excess/umbrella layers from the text below. Return a JSON object with keys \"umbrella\", \"umbrella_layer_2\", \"umbrella_layer_3\" as applicable.\n"
                            "- \"umbrella\" = primary excess (sits above GL, typical attachment $1M)\n"
                            "- \"umbrella_layer_2\" = second excess layer (e.g., $5M xs $5M)\n"
                            "- \"umbrella_layer_3\" = third excess layer (e.g., $5M xs $10M)\n"
                            "For each layer include: carrier, premium, total_premium, limits (Each Occurrence, Aggregate), attachment_point, tower_structure, forms_endorsements, subjectivities.\n"
                            "Do NOT merge separate quotes into one layer. Each quote with its own carrier = one layer.\n\n"
                            f"{_filename_hints}TEXT:\n{_tower_text}"
                        )
                        _tower_response = _create_with_room(
                            model=GPT_MODEL,
                            messages=[
                                {"role": "system", "content": "You are an insurance data extraction specialist. Extract all excess/umbrella tower layers as separate entries. Never merge distinct quotes."},
                                {"role": "user", "content": _tower_prompt},
                            ],
                            response_format={"type": "json_object"},
                            max_completion_tokens=8000,
                        )
                        _tower_data = json.loads(_tower_response.choices[0].message.content)
                        for _lk in ("umbrella", "umbrella_layer_2", "umbrella_layer_3"):
                            if _lk in _tower_data and isinstance(_tower_data[_lk], dict):
                                _lay = _tower_data[_lk]
                                if _lay.get("carrier") or _lay.get("premium"):
                                    _existing = data.get("coverages", {}).get(_lk, {})
                                    if not isinstance(_existing, dict) or not _existing.get("carrier"):
                                        data.setdefault("coverages", {})[_lk] = _lay
                                        logger.info(f"TOWER LAYER RECOVERED [{_lk}]: carrier={_lay.get('carrier','N/A')}, premium={_lay.get('premium',0)}")
            except Exception as _e_tv:
                logger.error(f"Tower validation failed: {_e_tv}")

            # ===== COMPETING GL DETECTION =====
            # If the document set contains more than one General Liability PDF but
            # only one general_liability coverage was extracted, run targeted GPT
            # passes to recover the other standalone GL quotes into
            # general_liability_alt_1 / general_liability_alt_2 slots.
            # Common case: Jasmin Hospitality submits a master GL quote (CSU) PLUS
            # a standalone carve-out GL for a single property (Premier Hotels) that
            # the carrier would not include on the master due to loss experience.
            try:
                _covs_gl = data.get("coverages", {}) if isinstance(data.get("coverages"), dict) else {}
                _gl_primary = _covs_gl.get("general_liability", {}) if isinstance(_covs_gl.get("general_liability"), dict) else {}
                _gl_alt_keys = [k for k in _covs_gl.keys() if k.startswith("general_liability_alt_")]
                _gl_slots_filled = (1 if _gl_primary.get("carrier") else 0) + len(_gl_alt_keys)

                _text_lower_gl = combined_text.lower()
                _file_markers_gl = re.findall(r"file:\s*([^\n]+\.pdf)", _text_lower_gl)
                logger.warning(f"PATCH-G v5 | GL DETECTION START | combined_text len={len(combined_text)} | gl_slots_filled={_gl_slots_filled} | files_found={len(_file_markers_gl)}")
                for _fm in _file_markers_gl:
                    logger.warning(f"PATCH-G |   file-marker: {_fm.strip()}")

                # Identify candidate GL filenames: must look like liability/GL quotes
                # and must NOT be excess, property, crime, EPLI, umbrella, etc.
                def _is_gl_file(fn: str) -> bool:
                    fl = fn.lower()
                    # Disqualifiers — excess or non-GL lines
                    if any(w in fl for w in (
                        "excess", " xs ", "x p", "umbrella", "property",
                        "epli", "crime", "cyber", "bond", "auto", "wc ",
                        "workers", "flood", "earthquake", "d&o", "pollution",
                        "breach", "management liability", "proex", "following form",
                    )):
                        return False
                    # Qualifiers — explicit GL-ish markers
                    if any(w in fl for w in (
                        "general liability", " gl ", "gl-", "_gl", " gl.",
                        "liability", "quote letter", "csu", "commercial gl",
                        "premises liability", "cgl",
                    )):
                        return True
                    return False

                # Patch F: content-based fallback. Some GL carve-out quotes have
                # filenames like "Premier Hotels LLC Renewal Quote with Bed Bug
                # Sublimit.pdf" that contain no "GL"/"liability" marker. Inspect
                # the per-file text block to catch these.
                # Patch G: verbose diagnostics to make failure cause visible.
                def _file_block_is_gl_by_content(fn: str) -> bool:
                    fl = fn.lower()
                    # Hard-exclude non-GL lines even if content references "general liability"
                    _disqualifiers = (
                        "excess", " xs ", "x p", "umbrella",
                        "epli", "crime", "cyber", "bond", "auto", "wc ",
                        "workers", "flood", "earthquake", "d&o", "pollution",
                        "breach", "management liability", "proex", "following form",
                    )
                    for _dq in _disqualifiers:
                        if _dq in fl:
                            logger.warning(f"PATCH-G | content-check {fn!r}: DISQUALIFIED by filename token {_dq!r}")
                            return False
                    # Locate the FILE: block (case-insensitive) in combined_text
                    _ltxt = combined_text.lower()
                    _marker = f"file: {fl}"
                    _start = _ltxt.find(_marker)
                    if _start < 0:
                        logger.warning(f"PATCH-G | content-check {fn!r}: FILE marker {_marker!r} NOT FOUND in combined_text")
                        return False
                    # Grab up to next FILE: marker or 40,000 chars, whichever first
                    _nxt = re.search(r"\n={10,}\nfile:\s", _ltxt[_start + 10:])
                    _end = _start + 10 + _nxt.start() if _nxt else min(len(_ltxt), _start + 40000)
                    _block = _ltxt[_start:_end]
                    logger.warning(f"PATCH-G | content-check {fn!r}: block found at {_start}, len={len(_block)}")
                    # Strong primary-GL signals — "Total General Liability Premium"
                    # or GL limits combined with Each Occurrence / Aggregate
                    _primary_gl_signals = [
                        "total general liability premium",
                        "coverage \u2013 general liability",
                        "coverage - general liability",
                        "coverage general liability",
                        "general liability limits",
                        "commercial general liability declarations",
                    ]
                    _hits = [sig for sig in _primary_gl_signals if sig in _block]
                    logger.warning(f"PATCH-G | content-check {fn!r}: primary-signal hits={_hits}")
                    if _hits:
                        _excess_markers = ("excess of $", "attachment point", "underlying limits")
                        _has_excess = any(m in _block for m in _excess_markers)
                        _has_primary_premium = "total general liability premium" in _block
                        if _has_excess and not _has_primary_premium:
                            logger.warning(f"PATCH-G | content-check {fn!r}: rejected (excess markers without primary premium)")
                            return False
                        logger.warning(f"PATCH-G | content-check {fn!r}: ACCEPTED via primary signals")
                        return True
                    # Weaker combo: "general liability" + "each occurrence" + a premium dollar figure
                    if ("general liability" in _block
                        and "each occurrence" in _block
                        and re.search(r"\$\s*[\d,]+(?:\.\d{2})?", _block)):
                        _excess_markers = ("excess of $", "attachment point")
                        if not any(m in _block for m in _excess_markers):
                            logger.warning(f"PATCH-G | content-check {fn!r}: ACCEPTED via weak combo")
                            return True
                    logger.warning(f"PATCH-G | content-check {fn!r}: REJECTED (no signals matched)")
                    return False

                _gl_files = []
                for f in _file_markers_gl:
                    _name_ok = _is_gl_file(f)
                    _content_ok = False if _name_ok else _file_block_is_gl_by_content(f)
                    logger.warning(f"PATCH-G | filter {f.strip()!r}: is_gl_file={_name_ok}, content_gl={_content_ok}")
                    if _name_ok or _content_ok:
                        _gl_files.append(f.strip())
                # Dedupe while preserving order
                _seen_gl = set(); _gl_files_unique = []
                for _f in _gl_files:
                    if _f not in _seen_gl:
                        _seen_gl.add(_f); _gl_files_unique.append(_f)

                _expected_gl = len(_gl_files_unique)
                logger.warning(f"PATCH-G | SUMMARY | expected_gl={_expected_gl} | slots_filled={_gl_slots_filled} | unique_files={_gl_files_unique}")
                if _expected_gl > _gl_slots_filled and _expected_gl >= 2 and _expected_gl <= 4:
                    logger.warning(f"COMPETING GL MISMATCH: expected {_expected_gl} GL quotes but only {_gl_slots_filled} extracted. Files: {_gl_files_unique}")

                    # Identify which file the primary GL came from (by carrier match)
                    _primary_carrier = (_gl_primary.get("carrier") or "").lower()
                    _primary_carrier_tokens = set()
                    for _tok in re.split(r"[^a-z0-9]+", _primary_carrier):
                        if len(_tok) >= 3:
                            _primary_carrier_tokens.add(_tok)

                    def _file_matches_primary(fn: str) -> bool:
                        if not _primary_carrier_tokens:
                            return False
                        fl = fn.lower()
                        return any(tok in fl for tok in _primary_carrier_tokens)

                    _unclaimed_gl_files = [f for f in _gl_files_unique if not _file_matches_primary(f)]
                    # If we cannot identify the primary's source file (or everything matches),
                    # still treat any files beyond the first as unclaimed
                    if not _unclaimed_gl_files and len(_gl_files_unique) > 1:
                        _unclaimed_gl_files = _gl_files_unique[1:]

                    # Run targeted GPT extraction per unclaimed file
                    _alt_index = 1
                    for _fname in _unclaimed_gl_files:
                        if _alt_index > 2:  # only two alt slots available
                            break
                        _alt_key = f"general_liability_alt_{_alt_index}"
                        if _alt_key in _covs_gl and _covs_gl[_alt_key].get("carrier"):
                            _alt_index += 1
                            continue

                        # Extract text sections relevant to this specific file
                        _fname_base = _fname.lower().replace(".pdf", "").strip()
                        _fname_tokens = [t for t in re.split(r"[^a-z0-9]+", _fname_base) if len(t) >= 3]
                        _gl_kw = ["general liability", "commercial general liability", "cgl",
                                  "per occurrence", "each occurrence", "aggregate limit",
                                  "products completed operations", "damage to premises",
                                  "personal and advertising", "medical expense",
                                  "assault and battery", "assault & battery",
                                  "sexual abuse", "abuse and molestation",
                                  "employee benefits", "hired and non-owned",
                                  "liquor liability", "named insured"] + _fname_tokens

                        # Bias the extraction window toward the specific filename
                        _sections = self._extract_relevant_sections(combined_text, _gl_kw, context_chars=25000)
                        # Additionally, pull the whole block for this FILE: marker if possible
                        _file_marker = f"FILE: {_fname}"
                        _idx = combined_text.find(_file_marker)
                        if _idx < 0:
                            # Case-insensitive fallback
                            _lower = combined_text.lower()
                            _lidx = _lower.find(f"file: {_fname.lower()}")
                            if _lidx >= 0:
                                _idx = _lidx
                        if _idx >= 0:
                            # Grab up to next FILE: marker or 40000 chars, whichever is smaller
                            _next_marker = re.search(r"\n={10,}\nFILE:\s", combined_text[_idx + 10:])
                            _end = _idx + 10 + _next_marker.start() if _next_marker else min(len(combined_text), _idx + 40000)
                            _file_block = combined_text[_idx:_end]
                            # Prepend the file block so GPT sees the specific quote first
                            _sections = _file_block + "\n\n--- ADDITIONAL CONTEXT ---\n\n" + _sections

                        if len(_sections) < 300:
                            logger.warning(f"COMPETING GL: too little text for {_fname}; skipping")
                            continue

                        _alt_prompt = (
                            f"The main extraction captured only the primary General Liability quote. The document set "
                            f"contains ANOTHER standalone General Liability quote in the file '{_fname}' — this is a "
                            f"COMPETING or CARVE-OUT quote for a different named insured or a specific location that is "
                            f"underwritten separately from the master GL policy. Extract it as a fresh general_liability "
                            f"coverage entry.\n\n"
                            f"Return a JSON object with a single key \"general_liability\" containing the full coverage "
                            f"shape: carrier, am_best_rating, premium, surplus_lines_tax, broker_fee, total_premium, "
                            f"policy_form (Occurrence vs Claims-Made), defense_provision, retroactive_date, deductible, "
                            f"retention, total_sales, rate_basis, limits (array of {{description, limit}} pairs — include "
                            f"the 6 standard CGL limits plus any sublimits like Assault & Battery, Sexual Abuse, HNOA, "
                            f"Employee Benefits), additional_coverages, forms_endorsements, subjectivities, "
                            f"schedule_of_classes, designated_premises (array of addresses covered by this quote), "
                            f"named_insured (the specific entity this carve-out covers).\n\n"
                            f"IMPORTANT: This is the quote in file '{_fname}', NOT the primary GL already extracted "
                            f"(carrier='{_gl_primary.get('carrier', 'UNKNOWN')}'). Do NOT re-emit the primary quote's data.\n\n"
                            f"TEXT:\n{_sections}"
                        )
                        try:
                            _alt_response = _create_with_room(
                                model=GPT_MODEL,
                                messages=[
                                    {"role": "system", "content": "You are an insurance data extraction specialist. Extract the SPECIFIC General Liability quote identified by the target filename. Do not merge it with other GL quotes in the document set."},
                                    {"role": "user", "content": _alt_prompt},
                                ],
                                response_format={"type": "json_object"},
                                max_completion_tokens=16000,
                            )
                            _alt_data = json.loads(_alt_response.choices[0].message.content)
                            _alt_gl = _alt_data.get("general_liability") if isinstance(_alt_data, dict) else None
                            if isinstance(_alt_gl, dict) and _alt_gl.get("carrier"):
                                # Refuse if carrier matches primary (duplicate)
                                _alt_carrier_lower = (_alt_gl.get("carrier") or "").lower()
                                if _primary_carrier and (_alt_carrier_lower == _primary_carrier or
                                                          any(tok in _alt_carrier_lower for tok in _primary_carrier_tokens if len(tok) >= 4)):
                                    logger.warning(f"COMPETING GL: alt carrier '{_alt_carrier_lower}' matches primary '{_primary_carrier}' — skipping {_fname}")
                                    continue
                                # PATCH I: Targeted re-extraction of schedule_of_classes +
                                # designated_premises on this alt GL's file text. The main
                                # competing-GL call often misses CSGA 408 04 08 Liability
                                # Premises Schedule tables because the keyword window does
                                # not include schedule-specific terms.
                                _alt_soc = _alt_gl.get("schedule_of_classes") or []
                                _alt_dp = _alt_gl.get("designated_premises") or []
                                if len(_alt_soc) < 2 or len(_alt_dp) < 1:
                                    try:
                                        _alt_schedule_text = _file_block if (_idx >= 0 and len(_file_block) > 1000) else _sections
                                        _alt_schedule_prompt = (
                                            f"From the General Liability quote in file '{_fname}', extract TWO things:\n\n"
                                            f"1. ALL physical street addresses that represent covered locations (designated_premises)\n"
                                            f"2. The COMPLETE Liability Premises Schedule / Schedule of Classes — EVERY row, EVERY location\n\n"
                                            f"Common form numbers: CSGA 408 04 08, CG 21 44, NXLL 110, FUT 1004, FUT 1005.\n"
                                            f"Common headers: 'Liability Premises Schedule', 'Schedule of Classes', 'Classification', "
                                            f"'Class Code', 'Exposure Basis', 'Rate', 'Premium'.\n\n"
                                            f"For Schedule of Classes, each row has: Location (e.g. 'Primary', 'Location 2', '1 of 7'), "
                                            f"Address, Classification (e.g. 'Hotels/Motels with pools 4+ stories'), Class Code (e.g. 45191, "
                                            f"58161, 61224, 45190, 47051, 20156), Exposure Basis (Gross Sales / Sales / Receipts / Each), "
                                            f"Exposure amount ($X), Rate, Premium ($X).\n\n"
                                            f"CRITICAL: Do NOT stop after 2-3 rows — extract the ENTIRE table. Hotels with 5+ locations "
                                            f"commonly have 9-15 rows (one per location, plus restaurant/liquor sublines).\n\n"
                                            f"Return JSON:\n"
                                            f'{{"designated_premises": ["Full address 1", "Full address 2", ...],\n'
                                            f'  "schedule_of_classes": [\n'
                                            f'    {{"location": "1 of 7", "address": "Street, City, ST Zip", "brand_dba": "Hotel name", '
                                            f'"classification": "Hotels/Motels with pools 4+ stories", "class_code": "45191", '
                                            f'"exposure_basis": "Gross Sales", "exposure": "$X", "rate": "X.XXXX", "premium": "$X"}}]}}\n\n'
                                            f"DOCUMENT TEXT:\n{_alt_schedule_text[:40000]}"
                                        )
                                        _alt_sched_resp = _create_with_room(
                                            model=GPT_MODEL,
                                            messages=[
                                                {"role": "system", "content": "You are an expert at extracting per-location liability exposure tables from insurance quotes. Return EVERY row of the Liability Premises Schedule."},
                                                {"role": "user", "content": _alt_schedule_prompt},
                                            ],
                                            response_format={"type": "json_object"},
                                            max_completion_tokens=16000,
                                        )
                                        _alt_sched_data = json.loads(_alt_sched_resp.choices[0].message.content)
                                        _new_soc = _alt_sched_data.get("schedule_of_classes", []) or []
                                        _new_dp = _alt_sched_data.get("designated_premises", []) or []
                                        if isinstance(_new_soc, list) and len(_new_soc) > len(_alt_soc):
                                            _alt_gl["schedule_of_classes"] = _new_soc
                                            logger.info(f"PATCH-I | alt GL {_alt_key}: schedule_of_classes = {len(_new_soc)} entries (was {len(_alt_soc)})")
                                        if isinstance(_new_dp, list) and len(_new_dp) > len(_alt_dp):
                                            _alt_gl["designated_premises"] = _new_dp
                                            logger.info(f"PATCH-I | alt GL {_alt_key}: designated_premises = {len(_new_dp)} entries (was {len(_alt_dp)})")
                                    except Exception as _e_sched:
                                        logger.error(f"PATCH-I | alt GL {_alt_key} schedule re-extraction failed: {_e_sched}")
                                data.setdefault("coverages", {})[_alt_key] = _alt_gl
                                logger.info(f"COMPETING GL RECOVERED [{_alt_key}]: carrier={_alt_gl.get('carrier','N/A')}, premium={_alt_gl.get('premium',0)}, file={_fname}")
                                _alt_index += 1
                            else:
                                logger.warning(f"COMPETING GL: extraction for {_fname} returned no carrier")
                        except Exception as _e_alt:
                            logger.error(f"COMPETING GL extraction failed for {_fname}: {_e_alt}")
            except Exception as _e_gl:
                logger.error(f"Competing GL detection failed: {_e_gl}")


            # ===== MULTI-PASS EXTRACTION =====
            # Pass 2: Focused forms & endorsements extraction for coverages missing them
            data = self._pass2_forms_extraction(data, combined_text)
            
            # Pass 3: Focused address extraction for GL missing designated_premises

            # Pass 2b: GL limits re-extraction if only standard 6 limits found
            _gl_cov = data.get("coverages", {}).get("general_liability", {})
            _gl_limits = _gl_cov.get("limits", []) if isinstance(_gl_cov, dict) else []
            if isinstance(_gl_cov, dict) and _gl_cov.get("carrier") and len(_gl_limits) < 10:
                logger.info(f"Pass 2b: GL has only {len(_gl_limits)} limits, re-extracting additional limits")
                _addl_kw = [
                    "employee benefits", "sexual abuse", "assault and battery",
                    "assault & battery", "hired and non-owned", "hired & non-owned",
                    "hnoa", "hired auto", "abuse or molestation", "each act",
                    "each event", "each claim", "sublimit", "sublimits of liability",
                    "additional limits", "endorsement schedule", "limits of insurance",
                    _gl_cov.get("carrier", "").split()[0] if _gl_cov.get("carrier") else ""
                ]
                _addl_text = self._extract_relevant_sections(combined_text, _addl_kw, context_chars=20000)
                if len(_addl_text) > 500:
                    _existing_descs = {(l.get("description", "") or "").lower() for l in _gl_limits if isinstance(l, dict)}
                    _addl_prompt = f"""The initial extraction found only {len(_gl_limits)} GL limits.
Hotel GL policies typically include additional limits beyond the standard 6 CGL limits.

Look for these ADDITIONAL limits in the text:
- Employee Benefits Liability (Each Claim and Aggregate)
- Sexual Abuse / Abuse & Molestation (Each Act/Occurrence and Aggregate)
- Assault and Battery (Each Event and Aggregate)
- Hired & Non-Owned Auto (HNOA) Liability

Already extracted: {', '.join(sorted(_existing_descs))}

Return JSON: {{"additional_limits": [{{"description": "Name", "limit": "$X"}}]}}
Only include limits NOT already extracted. If none found, return {{"additional_limits": []}}.

TEXT:
{_addl_text}"""
                    try:
                        _addl_resp = _create_with_room(
                            model=MINI_MODEL,
                            messages=[
                                {"role": "system", "content": "Extract additional GL limits beyond the standard 6 CGL limits."},
                                {"role": "user", "content": _addl_prompt}
                            ],
                            response_format={"type": "json_object"},
                            max_completion_tokens=4000
                        )
                        _addl_data = json.loads(_addl_resp.choices[0].message.content)
                        _addl_lims = _addl_data.get("additional_limits", [])
                        if _addl_lims and isinstance(_addl_lims, list):
                            for al in _addl_lims:
                                if isinstance(al, dict) and al.get("description"):
                                    if al["description"].lower() not in _existing_descs:
                                        _gl_limits.append(al)
                                        _existing_descs.add(al["description"].lower())
                            _gl_cov["limits"] = _gl_limits
                            logger.info(f"Pass 2b: GL now has {len(_gl_limits)} limits")
                        else:
                            logger.info("Pass 2b: No additional GL limits found")
                    except Exception as e:
                        logger.error(f"Pass 2b GL limits re-extraction failed: {e}")
            data = self._pass3_address_extraction(data, combined_text, all_items)
            
            # Pass 4: Focused sublimits extraction for property missing additional_coverages
            data = self._pass4_sublimits_extraction(data, combined_text)

            # PATCH M: Universal forms cleanup — runs AFTER all extraction passes so it
            # catches forms that bled through from sibling coverages in multi-quote
            # submissions. Cleans property AND umbrella (and excess variants). Idempotent.
            try:
                _covs = data.get("coverages", {}) if isinstance(data, dict) else {}
                for _pkey in ("property", "excess_property", "excess_property_2"):
                    _pcov = _covs.get(_pkey)
                    if not isinstance(_pcov, dict):
                        continue
                    _f = _pcov.get("forms_endorsements") or []
                    if isinstance(_f, list) and _f:
                        _c = _clean_property_forms_endorsements(_f)
                        if len(_c) != len(_f):
                            _c, _back, _src = _restore_property_quote_forms(_pkey, _pcov, _f, _c, all_items)
                            logger.info(
                                f"Patch M cleanup ({_pkey}): {len(_f)} -> {len(_c)} forms "
                                f"(stripped {len(_f) - len(_c)} non-property entries, "
                                f"kept {len(_back)} printed on the property quote)"
                            )
                            _pcov["forms_endorsements"] = _c
                            if _back:
                                _names = "; ".join(f"{b.get('form_number', '')} {b.get('description', '')}".strip()
                                                   for b in _back[:12])
                                _more = "" if len(_back) <= 12 else f" (+{len(_back) - 12} more)"
                                _ws = data.get("warnings")
                                if not isinstance(_ws, list):
                                    _ws = [_ws] if isinstance(_ws, str) and _ws.strip() else []
                                data["warnings"] = _ws + [
                                    f"Forms check — {_pkey}: kept {len(_back)} interline forms printed on "
                                    f"'{_src}' that the liability-forms filter would have removed: {_names}{_more}"]
                for _ukey in ("umbrella", "umbrella_layer_2", "umbrella_layer_3"):
                    _ucov = _covs.get(_ukey)
                    if not isinstance(_ucov, dict):
                        continue
                    _f = _ucov.get("forms_endorsements") or []
                    if isinstance(_f, list) and _f:
                        _c = _clean_umbrella_forms_endorsements(_f)
                        if len(_c) != len(_f):
                            logger.info(
                                f"Patch M cleanup ({_ukey}): {len(_f)} -> {len(_c)} forms "
                                f"(stripped {len(_f) - len(_c)} non-umbrella entries)"
                            )
                            _ucov["forms_endorsements"] = _c
                # Patch X: collapse duplicate form listings (plain + edition-dated)
                # across ALL coverages — quotes often list the same form twice.
                for _ckey, _ccov in _covs.items():
                    if not isinstance(_ccov, dict):
                        continue
                    _f = _ccov.get("forms_endorsements") or []
                    if isinstance(_f, list) and len(_f) > 1:
                        _d = _dedup_forms_endorsements(_f)
                        if len(_d) != len(_f):
                            logger.info(
                                f"Patch X dedup ({_ckey}): {len(_f)} -> {len(_d)} forms "
                                f"(merged {len(_f) - len(_d)} duplicate listings)"
                            )
                            _ccov["forms_endorsements"] = _d
            except Exception as _cleanup_err:
                logger.warning(f"Patch M forms cleanup failed (non-fatal): {_cleanup_err}")

            # HOTELBOUND PASS (Sep 2026): when one of the uploaded files is a HotelBound / RT
            # Specialty property quote, its parsed values supersede GPT (and any uploaded SOV)
            # for the PROPERTY section — runs last so nothing downstream overwrites it.
            try:
                _run_hotelbound_pass(data, all_items, combined_text)
            except Exception as _hb_err:
                logger.warning(f"HotelBound pass failed (non-fatal): {_hb_err}")

            # FORMS SCHEDULE AUDIT (Sep 15 2026): deterministic completeness check that
            # re-reads each liability quote's own forms schedule and appends every
            # numbered row GPT (or a cleaner above) dropped. Runs LAST so nothing can
            # strip the rows again. See forms_schedule_audit.py for the why.
            try:
                from forms_schedule_audit import run_forms_schedule_audit
                _audit_items = [{"filename": it.get("filename", ""), "text": it.get("text", "")}
                                for it in all_items]
                _aw = run_forms_schedule_audit(data, _audit_items, _forms_audit_reject_factory)
                if _aw:
                    logger.warning(f"Forms schedule audit raised {len(_aw)} warning(s)")
            except Exception as _fa_err:
                logger.warning(f"Forms schedule audit failed (non-fatal): {_fa_err}")

            # AUTO SCHEDULE CHECK (Dec 15 2026): every vehicle and rated driver printed on the
            # auto quote reaches the proposal. See auto_schedule_audit.py for the why.
            try:
                from auto_schedule_audit import run_auto_schedule_audit
                _an = run_auto_schedule_audit(
                    data, [{"filename": it.get("filename", ""), "text": it.get("text", "")} for it in all_items])
                if _an:
                    logger.warning(f"Auto schedule check added rows on {len(_an)} coverage(s)")
            except Exception as _as_err:
                logger.warning(f"Auto schedule check failed (non-fatal): {_as_err}")

            # GL LOCATION SCHEDULE (Dec 21 2026): when the liability quote prints its own
            # Schedule of Locations, that list decides which hotels get a Liability tick.
            # See gl_premises_audit.py for the why (Downtown Ocala / Anchor of Ocala).
            try:
                from gl_premises_audit import run_gl_premises_audit
                _gp = run_gl_premises_audit(
                    data, [{"filename": it.get("filename", ""), "text": it.get("text", "")} for it in all_items])
                if _gp:
                    logger.info(f"GL location schedule read for {len(_gp)} coverage(s)")
            except Exception as _gp_err:
                logger.warning(f"GL location schedule check failed (non-fatal): {_gp_err}")

            # DEDUCTIBLES NET (Dec 21 2026): a GL or auto coverage that came back without its
            # deductibles list gets it rebuilt from what the extraction does carry. See
            # deductible_fill.py for the why (gpt-6.2-sol returns only the fields the schema names).
            try:
                from deductible_fill import fill_missing_deductibles
                fill_missing_deductibles(data)
            except Exception as _df_err:
                logger.warning(f"Deductibles net failed (non-fatal): {_df_err}")

            # PREMIUM RECONCILIATION (Oct 12 2026): each coverage's premium / taxes / total
            # must agree with the figures printed on its own quote, and a line printed inside
            # another quote (Berkley's EPL coverage part inside the GL premium) is carved out
            # of the host so the lines still add up to the printed total. Jasmin Hospitality:
            # GL came back $119,974.32 instead of $120,099.32 and EPLI $2,255 was counted
            # twice. Runs LAST so nothing re-touches the premiums. See premium_reconcile.py.
            try:
                from premium_reconcile import run_premium_pass
                _pr_items = [{"filename": it.get("filename", ""), "text": it.get("text", "")}
                             for it in all_items]
                _pn = run_premium_pass(data, _pr_items)
                if _pn:
                    logger.info(f"Premium reconciliation adjusted {len(_pn)} coverage(s)")
            except Exception as _pr_err:
                logger.warning(f"Premium reconciliation failed (non-fatal): {_pr_err}")

            # QUOTE DETAIL PASSES (Oct 20 2026, Vista Lodging): deterministic reads of what the
            # model missed or misread on three kinds of quote. Each one is non-fatal.
            #  - terrorism_liability: the liability extension schedule of a terrorism policy
            #    (AEGIS Terror Shield printed page 40: $2M each claim / aggregate, claims made)
            #  - workers_comp_quote: admitted status, rating basis, premium build-up and payment
            #    plans from the printed WC quote (Markel mPortal)
            #  - program_sponsor: the umbrella program's sponsor (Paramount Real Estate Group,
            #    Inc.) never appears as one of the client's named insureds
            #  - subjectivity_rules (Oct 28 2026): PartnerRe umbrella / Starr property broker-only
            #    subjectivities left off, PartnerRe paperwork deadlines 30 -> 5 days; on every
            #    carrier the surplus lines licensee warranty and "quotes are valid for 30 days"
            #    are left off (Nov 24 2026)
            #  - active_assailant (Dec 22 2026): an active assailant / deadly weapons protection
            #    quote is its own line, never Terrorism / TRIA; a Beazley quote's limit, deductible,
            #    sublimits, forms and subjectivities are set from the quote
            #  - starstone_umbrella (Dec 22 2026): a StarStone umbrella gets the quote's Minimum
            #    Requirements for Underlying Limits table and the application answers it is
            #    written on; the subjectivity rules then leave off the application's Loss
            #    History entry fields
            # OCR review notes (pages whose figures two reads could not confirm, Nov 4 2026)
            try:
                _ocr_ws = []
                for it in all_items:
                    for _lvl, _on in _OCR_REVIEW_NOTES.pop(it.get("filename", ""), []) or []:
                        if _lvl == "review":
                            _ocr_ws.append(f"REVIEW REQUIRED — '{it.get('filename', '')}' is a scanned / image-only "
                                           f"file and {_on}. Check those values against the quote before sending.")
                        elif _lvl == "scrambled":
                            _ocr_ws.append(f"OCR check — '{it.get('filename', '')}' has a scrambled text layer (its fonts "
                                           f"carry no character map), so {_on}. Check its limits, forms and premium "
                                           f"against the PDF before sending.")
                        else:
                            _ocr_ws.append(f"OCR check — '{it.get('filename', '')}' (scanned / image-only), {_on}.")
                if _ocr_ws:
                    _ws0 = data.get("warnings")
                    if not isinstance(_ws0, list):
                        _ws0 = [_ws0] if isinstance(_ws0, str) and _ws0.strip() else []
                    data["warnings"] = _ws0 + _ocr_ws
            except Exception as _ocr_w_err:
                logger.warning(f"OCR notes failed (non-fatal): {_ocr_w_err}")
            _qd_items = [{"filename": it.get("filename", ""), "text": it.get("text", "")} for it in all_items]
            for _mod, _fn in (("terrorism_liability", "run_terrorism_liability_pass"),
                              ("workers_comp_quote", "run_workers_comp_pass"),
                              ("program_sponsor", "run_program_sponsor_pass"),
                              ("excess_liquor", "run_excess_liquor"),
                              ("active_assailant", "run_active_assailant_pass"),
                              ("starstone_umbrella", "run_starstone_umbrella_pass"),
                              ("subjectivity_rules", "run_subjectivity_rules")):
                try:
                    _pass = getattr(__import__(_mod), _fn)
                    _qn = _pass(data, _qd_items)
                    if _qn:
                        logger.info(f"{_mod}: {len(_qn)} note(s)")
                except Exception as _qd_err:
                    logger.warning(f"{_mod} pass failed (non-fatal): {_qd_err}")

            return data

        except ExtractionReplyError as e:
            logger.error(f"Main extraction gave no usable answer: {e}")
            return {"error": str(e)}
        except json.JSONDecodeError as e:
            logger.error(f"GPT returned invalid JSON: {e}")
            return {"error": f"The AI's answer could not be read ({e}). Click Extract & Analyze to try again."}
        except Exception as e:
            logger.error(f"GPT extraction failed: {e}\n{traceback.format_exc()}")
            return {"error": f"AI extraction failed: {e}\n\nTraceback:\n{traceback.format_exc()}"}

    @staticmethod
    def _extract_relevant_sections(combined_text: str, keywords: list, context_chars: int = 8000) -> str:
        """Extract sections of text surrounding keyword matches to reduce token usage.

        Instead of sending the entire document to GPT for focused passes,
        extract windows of text around relevant keywords. Falls back to
        truncated full text if no keywords match.
        """
        text_lower = combined_text.lower()
        # Find all keyword positions
        positions = set()
        for kw in keywords:
            start = 0
            kw_lower = kw.lower()
            while True:
                idx = text_lower.find(kw_lower, start)
                if idx == -1:
                    break
                positions.add(idx)
                start = idx + 1

        if not positions:
            # No keyword matches - fall back to first + last portions of text
            max_len = context_chars * 2
            if len(combined_text) <= max_len:
                return combined_text
            return combined_text[:context_chars] + "\n\n[...]\n\n" + combined_text[-context_chars:]

        # Build windows around each match position, merge overlapping windows
        half = context_chars // 2
        windows = []
        for pos in sorted(positions):
            win_start = max(0, pos - half)
            win_end = min(len(combined_text), pos + half)
            windows.append((win_start, win_end))

        # Merge overlapping windows
        merged = [windows[0]]
        for ws, we in windows[1:]:
            prev_s, prev_e = merged[-1]
            if ws <= prev_e:
                merged[-1] = (prev_s, max(prev_e, we))
            else:
                merged.append((ws, we))

        # Extract and join sections
        sections = []
        for ws, we in merged:
            sections.append(combined_text[ws:we])

        result = "\n\n[...]\n\n".join(sections)
        # Cap at reasonable size
        if len(result) > context_chars * 4:
            result = result[:context_chars * 4]
        return result

    def _pass2_forms_extraction(self, data: dict, combined_text: str) -> dict:
        """Pass 2: Focused extraction of forms & endorsements for coverages that have too few.
        Uses gpt-5.4-mini for speed since this is a focused extraction task."""
        covs = data.get("coverages", {})
        if not isinstance(covs, dict):
            return data
        
        PASS_MODEL = GPT_MODEL  # Patch AC: full model. Mini repeatedly truncated
        # long lettered attachment schedules (Starr a.-rrr., ~70 forms) even with
        # the full source file prepended and explicit extract-every-item rules.
        # One focused call per coverage — cost delta is pennies per proposal.
        
        # Check which coverages need forms extraction
        # GL/Property quotes typically have 30-60+ forms - use higher thresholds
        # to ensure Pass 2 re-extracts when initial pass captured only a partial list
        _forms_thresholds = {
            "general_liability": 25,  # GL forms schedules are typically 30-60+ forms
            "property": 25,           # Property typically 20-60+ forms (Starr can have 50+)
            "umbrella": 20,           # Umbrella schedules typically 25-45 entries
                                      # (StarStone/Navigators/Allianz lead-umbrella
                                      # quotes carry 30+ plain-text exclusions)
            "umbrella_layer_2": 20,
            "umbrella_layer_3": 20,
            "crime": 5,
            "epli": 8,                # Travelers EPL dec ITEM 11 lists 30+ forms
        }
        needs_forms = []
        for key in ["property", "general_liability", "umbrella", "umbrella_layer_2", "umbrella_layer_3", "crime", "epli"]:
            cov = covs.get(key, {})
            if not cov or not cov.get("carrier"):
                continue
            existing_forms = cov.get("forms_endorsements", [])
            form_count = len(existing_forms) if isinstance(existing_forms, list) else 0
            threshold = _forms_thresholds.get(key, 5)
            if form_count < threshold:
                needs_forms.append(key)
                logger.info(f"Pass 2: {key} has only {form_count} forms (threshold={threshold}), will re-extract")
        
        if not needs_forms:
            logger.info("Pass 2 (forms): All coverages have sufficient forms, skipping")
            return data
        
        logger.info(f"Pass 2 (forms): Extracting forms for {needs_forms}")
        
        coverage_display = {
            "property": "Property", "general_liability": "General Liability",
            "umbrella": "Umbrella/Excess Layer 1", "umbrella_layer_2": "Excess Layer 2",
            "umbrella_layer_3": "Excess Layer 3", "crime": "Crime/Fidelity",
            "epli": "Employment Practices Liability (EPLI)"
        }
        
        for cov_key in needs_forms:
            cov = covs[cov_key]
            carrier = cov.get("carrier", "unknown")
            display = coverage_display.get(cov_key, cov_key)
            is_umbrella = cov_key in ("umbrella", "umbrella_layer_2", "umbrella_layer_3")

            # Use smart text selection to reduce token usage
            forms_keywords = [
                "forms schedule", "endorsement schedule", "forms list", "schedule of forms",
                "CP 00", "CG 00", "CG 20", "CG 21", "CG 22", "CG 24", "CG 34", "CG 40",
                "IL 00", "IL 01", "IL 09", "IL DS", "NASC", "NXLL", "CSXC",
                "FUT ", "GLF", "EPL", "CYB", "WPA ", "EP100",
                "EXL ", "HS XS", "HS IL", "CX 00", "CX 21",
                "PR 0", "PR 9", "SSPN", "NMA", "LMA", "Starr", "6133",
                "form number", "endorsement", "form name", "edition", "coverage line",
                "attach and form part", "Additional Endorsements",
                carrier.split()[0] if carrier else "",
                display.lower()
            ]
            # Patch AC: Travelers claims-made keywords are EPLI-ONLY. When they
            # were in the shared list, every coverage's keyword windows filled
            # with Travelers EPLI policy text — umbrella extraction came back
            # empty and LIA-/AFE-/NTC- forms bled into the property table.
            if cov_key == "epli":
                forms_keywords += [
                    "FORMS AND ENDORSEMENTS ATTACHED",
                    "LIA-", "EPL-", "AFE-", "ACF-",
                    "THIS ENDORSEMENT CHANGES THE POLICY",
                ]
            # Umbrella PDFs frequently list exclusions/endorsements as plain-text
            # headings (no form code), so widen the keyword net to capture those
            # sections (e.g., "Terms and Conditions of Lead Umbrella", "ABUSE OR
            # MOLESTATION EXCLUSION", "HUMAN TRAFFICKING EXCLUSION").
            if is_umbrella:
                forms_keywords += [
                    "Terms and Conditions of Lead Umbrella",
                    "Schedule of Endorsements",
                    "FOLLOWING FORM EXCESS LIABILITY",
                    "EXCESS LIABILITY - DECLARATIONS",
                    "EXCESS LIABILITY - JACKET",
                    "ABUSE OR MOLESTATION EXCLUSION",
                    "ABUSE AND MOLESTATION EXCLUSION",
                    "HUMAN TRAFFICKING EXCLUSION",
                    "ASSAULT AND BATTERY EXCLUSION",
                    "ASSAULT OR BATTERY EXCLUSION",
                    "COMMUNICABLE DISEASES EXCLUSION",
                    "POLLUTION EXCLUSION",
                    "PROFESSIONAL LIABILITY EXCLUSION",
                    "DESIGNATED PREMISES",
                    "CROSS LIABILITY",
                    "EMPLOYMENT RELATED PRACTICES EXCLUSION",
                    "TOTAL POLLUTION EXCLUSION",
                    "PERFLUOROALKYL", "PFAS",
                    "ANTI STACKING", "ANTI-STACKING",
                    "MEMBER POLICY LIMITATION",
                    "GENERAL AGGREGATE ENDORSEMENT",
                    "COVERAGE ENHANCEMENT ENDORSEMENT",
                ]
            relevant_text = self._extract_relevant_sections(combined_text, forms_keywords, context_chars=25000)

            # Patch Y: bias extraction toward the coverage's OWN source file.
            # In multi-quote submissions the keyword windows are dominated by
            # whichever file mentions "endorsement"/"form" most, so the target
            # carrier's full schedule (e.g. Starr's lettered a.-rrr. attachment
            # list spanning 3 pages) gets clipped. Find the FILE block that
            # mentions this coverage's carrier the most and prepend it whole.
            try:
                _carrier_token = (carrier.split()[0] if carrier and carrier != "unknown" else "").lower().strip(",.")
                if _carrier_token and len(_carrier_token) >= 4:
                    _blocks = re.split(r"\n={10,}\nFILE:\s*", combined_text)
                    _best_blk = None
                    _best_ct = 0
                    for _blk in _blocks[1:]:
                        _ct = _blk.lower().count(_carrier_token)
                        if _ct > _best_ct:
                            _best_ct, _best_blk = _ct, _blk
                    if _best_blk and _best_ct >= 2:
                        _best_cap = _best_blk[:60000]
                        relevant_text = ("FILE: " + _best_cap +
                                         "\n\n--- ADDITIONAL CONTEXT ---\n\n" + relevant_text)
                        logger.info(f"Pass 2: prepended source-file block for {cov_key} "
                                    f"(carrier token '{_carrier_token}' x{_best_ct}, {len(_best_cap)} chars)")
            except Exception as _sf_err:
                logger.warning(f"Pass 2 source-file bias failed for {cov_key}: {_sf_err}")

            # For umbrella, build an extended prompt that tells GPT to capture
            # plain-text exclusion names (no form code) as forms_endorsements
            # entries — and to reject GL/property forms that leak in from
            # other quotes in the same submission.
            if is_umbrella:
                prompt = f"""Extract EVERY form, endorsement, and EXCLUSION from this insurance document for the {display} coverage issued by {carrier}.

CRITICAL RULES FOR UMBRELLA/EXCESS LIABILITY EXTRACTION:

1. Many umbrella endorsements have NO form code — they appear as plain-text
   headings under sections like "Terms and Conditions of Lead Umbrella",
   "Schedule of Endorsements", or "FOLLOWING FORM EXCESS LIABILITY". Capture
   these too — set form_number to "" (empty string) and put the full heading
   in the description field.

   Examples of plain-text umbrella exclusions to capture:
   - "ABUSE OR MOLESTATION EXCLUSION"
   - "HUMAN TRAFFICKING EXCLUSION"
   - "ASSAULT AND BATTERY EXCLUSION"
   - "COMMUNICABLE DISEASES EXCLUSION"
   - "POLLUTION EXCLUSION WITH HOSTILE FIRE EXCEPTION"
   - "PROFESSIONAL LIABILITY EXCLUSION"
   - "EMPLOYMENT RELATED PRACTICES EXCLUSION"
   - "COVERAGE ENHANCEMENT ENDORSEMENT"
   - "ANTI STACKING OF LIMITS CONDITION"

2. Do NOT include forms that belong to the underlying GL or Property quotes.
   Specifically reject these prefixes from the umbrella forms list (they
   belong to the GL or Property carrier, not the umbrella):
   - FUT, FUT-SS  (Southlake / Futuristic Underwriters GL)
   - FLSL, FLNOTICE, GL STATE NOTICE  (Florida GL surplus-lines notices)
   - EP100, EPL, CYB, WPA  (GL-package add-ons)
   - CP, PR, HSIC SP, HSIC PR, SSPN, LMA, 6133, TC, VR, EC, EB  (property)
     (HSIC CX ES / HSIC EX DS / CX forms are Houston Specialty EXCESS forms - KEEP them)
   - CG, AD, AI, DE, JA, GLF  (GL ISO + carrier)
   - LL, CA  (liquor, auto)
   - EMD, EMO, EGD, PN  (EPLI)

3. Include umbrella-native forms with these prefixes/patterns:
   - CSXC, EXL, HS XS, NXLL  (excess form families)
   - Carrier-specific forms whose issuer matches "{carrier}"
   - Any form/endorsement listed under the umbrella's own forms schedule
   - Plain-text exclusion/endorsement names from the umbrella PDF's
     endorsement schedule (per rule 1 above)

4. Format: {{"form_number": "XX 00 00 MM/YY" or "", "description": "Full description"}}

Return a JSON object with exactly one key:
{{"forms_endorsements": [{{"form_number": "...", "description": "..."}}]}}

DOCUMENT TEXT:
{relevant_text}"""
            else:
                # Patch AC: the Travelers ITEM-11 pairing rule applies ONLY to
                # EPLI extraction. In the shared prompt it caused GPT to emit
                # Travelers LIA-/AFE-/NTC- forms into the PROPERTY forms list
                # whenever an EPLI file was in the same submission.
                if cov_key == "epli":
                    _claims_made_rule = """- CLAIMS-MADE DEC FORM LISTS (Travelers EPLI etc.): ITEM 11 "FORMS AND ENDORSEMENTS ATTACHED
  AT ISSUANCE" lists semicolon-separated numbers like "LIA-19182-0724" (= form LIA-19182,
  edition 07-24). Pair EVERY number with the endorsement TITLE from the policy body — each
  attached endorsement has a centered heading (e.g. "AMEND SETTLEMENT CONDITION ENDORSEMENT")
  and its form number in the page footer ("LIA-19182 Ed. 07-24"). Emit
  {"form_number": "LIA-19182 07-24", "description": "Amend Settlement Condition Endorsement"}.
"""
                else:
                    _claims_made_rule = """- Extract ONLY forms belonging to the {display} quote issued by {carrier}. Do NOT include
  forms from other quote files in the submission (e.g. a Travelers EPLI policy's LIA-/EPL-/
  AFE-/NTC- forms, or another carrier's schedule).
""".replace("{display}", display).replace("{carrier}", carrier)
                prompt = f"""Extract EVERY form number and endorsement from this insurance document for the {display} coverage issued by {carrier}.

Rules:
- Extract EVERY form/endorsement number with its full description and edition date
- Format: {{"form_number": "XX 00 00 MM/YY", "description": "Full description"}}
- Include ALL forms from the forms schedule, endorsement schedule, or forms list
- Do NOT skip any forms even if the list is very long
- Include standard forms (e.g., CP 00 10, CG 00 01) AND manuscript/carrier-specific forms
- For NASC/NXLL/CSXC forms, include the full number and description
- LETTERED ATTACHMENT SCHEDULES: carrier quotes (e.g. Starr) often list endorsements as a
  LETTERED list ("The following Endorsements/Additional Endorsements will attach and form
  part of the policy" with items a., b., ... z., aa., bb., ... zzz.) where the DESCRIPTION
  is on the left and the FORM NUMBER on the right (e.g. "Backup of Sewers and Drains  PR 913").
  These schedules frequently contain 50-80 endorsements and CONTINUE ACROSS PAGE BREAKS —
  extract EVERY lettered item through the very last one. Do NOT stop after the first page
  of the schedule.
{_claims_made_rule}
Return a JSON object with exactly one key:
{{"forms_endorsements": [{{"form_number": "...", "description": "..."}}]}}

DOCUMENT TEXT:
{relevant_text}"""
            
            try:
                response = _create_with_room(
                    model=PASS_MODEL,
                    messages=[
                        {"role": "system", "content": "You are an expert insurance forms extraction assistant. Extract every form number and endorsement exactly as written."},
                        {"role": "user", "content": prompt}
                    ],
                    response_format={"type": "json_object"},
                    max_completion_tokens=16000
                )
                result = json.loads(response.choices[0].message.content)
                forms = result.get("forms_endorsements", [])
                # ---- FORMS PREFIX VALIDATION ----
                # Property uses CP/TC/VR/EC/EB/CPF/CFP prefixes (ISO + Vantage Risk/Tower Hill)
                # GL uses CG/GLF/AD/AI/DE/JA/NXLL/NASC; Liquor uses LL; Auto uses CA
                # Umbrella uses CSXC/EXL/HS XS/FUT/XS/CX
                _prop_pfx = ("CP ", "CPF", "CFP", "TC ", "VR ", "EC ", "EB-", "EB0", "MS PR", "MS DEC", "MS EBC", "HSIC SP", "HSIC SOS", "MS GEN")
                # NOTE: FUT belongs to GL (Southlake/Futuristic Underwriters), NOT umbrella.
                # Earlier versions of this code listed FUT as an umbrella prefix which caused
                # FUT GL forms to be accepted into umbrella forms_endorsements. Moved to _gl_pfx.
                _gl_pfx = ("CG ", "AD ", "AI ", "DE ", "JA ", "NXLL", "NASC", "GLF", "GL ", "FUT ")
                _umb_pfx = ("CSXC", "EXL ", "HS XS", "XS ", "CX ")
                _liq_pfx = ("LL ", "LL-", "LL FLIQL")
                _auto_pfx = ("CA ", "CA-")
                _gl_pkg_pfx = ("EPL", "CYB", "WPA", "EP1", "FLSL", "SSIC", "FUT-SS", "FUT SS", "GL STATE")
                if forms and cov_key in ("general_liability", "umbrella", "umbrella_layer_2", "umbrella_layer_3"):
                    prop_ct = sum(1 for f in forms if isinstance(f, dict) and
                                 str(f.get("form_number", "")).upper().startswith(_prop_pfx))
                    rel_ct = 0
                    if cov_key == "general_liability":
                        rel_ct = sum(1 for f in forms if isinstance(f, dict) and
                                    str(f.get("form_number", "")).upper().startswith(_gl_pfx))
                    else:
                        rel_ct = sum(1 for f in forms if isinstance(f, dict) and
                                    str(f.get("form_number", "")).upper().startswith(_umb_pfx + _gl_pfx))
                    if prop_ct > 5 and rel_ct < 3:
                        logger.warning(f"Pass 2: REJECTED {len(forms)} forms for {cov_key} - "
                                      f"{prop_ct} property prefixes vs {rel_ct} relevant. "
                                      f"These are property forms incorrectly extracted for {cov_key}.")
                        forms = []
                    elif prop_ct > 0 and rel_ct > 0:
                        filtered = [f for f in forms if isinstance(f, dict) and
                                   not str(f.get("form_number", "")).upper().startswith(_prop_pfx)]
                        logger.info(f"Pass 2: Filtered {len(forms) - len(filtered)} property forms from {cov_key}, keeping {len(filtered)}")
                        forms = filtered
                # Inverse: reject GL/liquor/auto/umbrella forms leaking into property coverage
                if forms and cov_key in ("property", "excess_property", "excess_property_2"):
                    _nonprop = _gl_pfx + _umb_pfx + _liq_pfx + _auto_pfx + _gl_pkg_pfx
                    nonprop_ct = sum(1 for f in forms if isinstance(f, dict) and
                                    str(f.get("form_number", "")).upper().startswith(_nonprop))
                    prop_ct2 = sum(1 for f in forms if isinstance(f, dict) and
                                  str(f.get("form_number", "")).upper().startswith(_prop_pfx))
                    if nonprop_ct > 5 and prop_ct2 < 3:
                        logger.warning(f"Pass 2: REJECTED {len(forms)} forms for {cov_key} - "
                                      f"{nonprop_ct} non-property prefixes vs {prop_ct2} property. "
                                      f"These are GL/liquor/auto forms incorrectly extracted for property.")
                        forms = []
                    elif nonprop_ct > 0:
                        filtered = [f for f in forms if isinstance(f, dict) and
                                   not str(f.get("form_number", "")).upper().startswith(_nonprop)]
                        logger.info(f"Pass 2: Filtered {len(forms) - len(filtered)} non-property forms from {cov_key}, keeping {len(filtered)}")
                        forms = filtered
                existing_count = len(cov.get("forms_endorsements", []) or [])
                if forms and isinstance(forms, list) and len(forms) > existing_count:
                    cov["forms_endorsements"] = forms
                    logger.info(f"Pass 2: Extracted {len(forms)} forms for {cov_key} (was {existing_count})")
                elif forms and isinstance(forms, list) and len(forms) > 0:
                    logger.info(f"Pass 2: Found {len(forms)} forms for {cov_key} but not better than existing {existing_count}")
                else:
                    logger.warning(f"Pass 2: No forms found for {cov_key} in focused extraction")
            except Exception as e:
                logger.error(f"Pass 2 forms extraction failed for {cov_key}: {e}")
        
        return data

    def _pass3_address_extraction(self, data: dict, combined_text: str, all_items: list = None) -> dict:
        """Pass 3: Focused extraction of covered addresses for GL.
        Uses gpt-5.4-mini for speed since this is a focused extraction task."""
        PASS_MODEL = GPT_MODEL      
        covs = data.get("coverages", {})
        gl = covs.get("general_liability", {})
        
        if not gl or not gl.get("carrier"):
            logger.info("Pass 3 (addresses): No GL coverage found, skipping")
            return data
        
        # Check if GL data is complete - trigger re-extraction when:
        # 1. designated_premises < 3 (GPT often captures only 1-2 in initial pass)
        # 2. schedule_of_classes count is much less than SOV location count (truncated table)
        dp = gl.get("designated_premises", [])
        dp_count = len(dp) if isinstance(dp, list) else 0
        soc = gl.get("schedule_of_classes", [])
        soc_count = len(soc) if isinstance(soc, list) else 0

        # Get SOV location count for comparison
        sov_data = data.get("sov_data")
        sov_count = len(sov_data.get("locations", [])) if sov_data and isinstance(sov_data, dict) else 0

        # Determine if re-extraction is needed
        dp_seems_complete = dp_count >= max(sov_count, 3)
        soc_seems_complete = soc_count >= max(sov_count, 5)

        if dp_seems_complete and soc_seems_complete:
            logger.info(f"Pass 3 (addresses): GL has {dp_count} premises and {soc_count} classes "
                       f"(SOV has {sov_count} locations), both seem complete - skipping")
            return data

        logger.info(f"Pass 3 (addresses): GL has {dp_count} premises and {soc_count} classes "
                   f"(SOV has {sov_count} locations) - running focused re-extraction")

        # Use smart text selection for address-related content
        # Use larger context window to capture full Schedule of Classes tables
        address_keywords = [
            "CG 21 44", "NXLL 110", "designated premises", "schedule of hazards",
            "schedule of locations", "covered premises", "insured locations",
            "location address", "schedule of classes", "Hotels/Motels",
            "class code", "exposure basis", "Gross Sales", "FUT 1004", "FUT 1005",
            "location#", "Primary", "45191", "16910", "58173", "Gross Sales", "named insured", "FUT 1007"
        ]
        # Use the FULL text of the GL file (not the truncated combined_text)
        # The GL file in combined_text may be heavily truncated by budget allocation
        gl_source_text = combined_text  # fallback
        if all_items:
            gl_keywords = ["gl", "general liability", "commercial general"]
            for item in all_items:
                fn_lower = item.get("filename", "").lower()
                if any(kw in fn_lower for kw in gl_keywords):
                    full_gl_text = item.get("header", "") + item.get("text", "")
                    if len(full_gl_text) > len(gl_source_text) * 0.5:
                        gl_source_text = full_gl_text
                        gl_fn = item.get("filename", "unknown")
                        logger.info(f"Pass 3: Using full GL file text ({len(full_gl_text)} chars) "
                                   f"from {gl_fn!r} instead of truncated combined_text")
                        break
        relevant_text = self._extract_relevant_sections(gl_source_text, address_keywords, context_chars=40000)

        prompt = f"""From this General Liability insurance document, extract TWO things:

1. ALL physical street addresses that represent covered locations (designated_premises)
2. The COMPLETE Schedule of Classes table (schedule_of_classes) - EVERY row, EVERY location

Look for addresses in:
- CG 21 44 or NXLL 110 (Limitation of Coverage to Designated Premises) form
- Schedule of Hazards / Schedule of Locations / FUT 1005
- Any numbered list of addresses (e.g., "1) 4285 Highway 51, LaPlace, LA 70068")
- Any section listing covered premises, designated locations, or insured locations
- The declarations page showing location addresses

For Schedule of Classes (FUT 1004 or similar form):
- Extract EVERY row - there may be 10-15+ rows spanning multiple locations
- Each row has: Location (e.g., "Primary", "location#3", "location#8"), Class Code (e.g., 45191), Description, Exposure Amount, Rate, Premium
- Include ALL locations: Primary, location#3, location#4, ..., location#12, etc.
- Include restaurant/liquor entries (class codes 16910, 58173) as separate rows
- CRITICAL: Do NOT stop after 3-4 rows. Extract the ENTIRE table.
- The exposure amount is the dollar figure (e.g., $3,200,000) - this represents Gross Sales for that location

Rules:
- Extract the COMPLETE street address including street number, street name, city, state, and zip
- Include ALL addresses, even if they span multiple pages
- Do NOT include PO Boxes or mailing addresses - only physical location addresses
- Each address should be a separate entry

Return a JSON object:
{{"designated_premises": ["Full address 1", "Full address 2", ...],
  "schedule_of_classes": [{{"location": "Primary", "address": "Street, City, ST Zip", "brand_dba": "Hotel name", "classification": "Hotels and Motels - with pools", "class_code": "45191", "exposure_basis": "Gross Sales", "exposure": "$3,200,000", "rate": "5.8653", "premium": "$18,769"}}]}}

DOCUMENT TEXT:
{relevant_text}"""
        
        try:
            response = _create_with_room(
                model=PASS_MODEL,
                messages=[
                    {"role": "system", "content": "You are an expert at extracting location data from insurance documents. Extract every covered location address AND every row from the Schedule of Classes table. Do NOT truncate - include ALL rows."},
                    {"role": "user", "content": prompt}
                ],
                response_format={"type": "json_object"},
                max_completion_tokens=16000
            )
            result = json.loads(response.choices[0].message.content)
            
            addresses = result.get("designated_premises", [])
            if addresses and isinstance(addresses, list) and len(addresses) > dp_count:
                gl["designated_premises"] = addresses
                logger.info(f"Pass 3: Extracted {len(addresses)} designated premises for GL (was {dp_count})")
            elif addresses and isinstance(addresses, list) and len(addresses) > 0:
                logger.info(f"Pass 3: Found {len(addresses)} addresses but not better than existing {dp_count}")
            
            # Also update schedule_of_classes if it was empty or incomplete
            soc = result.get("schedule_of_classes", [])
            existing_soc = gl.get("schedule_of_classes", [])
            if soc and isinstance(soc, list) and len(soc) >= len(existing_soc):
                # Use Pass 3 result - it used focused prompt with larger context window
                gl["schedule_of_classes"] = soc
                logger.info(f"Pass 3: Updated schedule_of_classes to {len(soc)} entries (was {len(existing_soc)})")
            return data
        except Exception as e:
            logger.warning(f"Pass 3 address extraction failed: {e}")
            return data

    def _pass4_sublimits_extraction(self, data: dict, combined_text: str) -> dict:
        """Pass 4: Focused extraction of property sublimits/extensions.
        Uses gpt-5.4-mini for speed since this is a focused extraction task."""
        PASS_MODEL = MINI_MODEL
        covs = data.get("coverages", {})
        prop = covs.get("property", {})
        
        if not prop or not prop.get("carrier"):
            logger.info("Pass 4 (sublimits): No property coverage found, skipping")
            return data
        
        # Check if additional_coverages is already populated
        ac = prop.get("additional_coverages", [])
        if ac and isinstance(ac, list) and len(ac) >= 5:
            logger.info(f"Pass 4 (sublimits): Property already has {len(ac)} sublimits, skipping")
            return data
        
        logger.info(f"Pass 4 (sublimits): Property has only {len(ac) if ac else 0} sublimits, running focused extraction")
        
        # Use smart text selection for sublimit-related content
        sublimit_keywords = [
            "sublimit", "extension of coverage", "additional coverage",
            "coverage extension", "supplemental", "flood", "earthquake",
            "equipment breakdown", "ordinance or law", "spoilage",
            "business income", "debris removal", "pollutant cleanup",
            "utility services", "sewer", "drain backup", "mold", "fungi",
            "ingress", "egress", "contingent business",
            "additional coverages included", "policy coverages", "valuable papers", "accounts receivable", "water backup", "outdoor signs", "fire department service charge",
        ]
        relevant_text = self._extract_relevant_sections(combined_text, sublimit_keywords, context_chars=10000)

        prompt = f"""From this Property insurance document, extract ALL sublimits of liability, extensions of coverage, and additional coverages.

Look for sections titled:
- Sublimits of Liability
- Extensions of Coverage
- Additional Coverages
- Coverage Extensions
- Supplemental Coverages
- Additional Coverages Included (Tower Hill / Vantage Risk quotes use this exact section name listing form-included coverages)
- Policy Coverages (Tower Hill per-premise sub-table listing Ordinance or Law A, Ordinance or Law B/C, Valuable Papers, Business Income with Extra Expense Coverage, Accounts Receivable, Debris Removal, Pollutant Removal and Clean Up, Water Backup)
- Any table or list showing coverage descriptions with dollar limits

Common property sublimits to look for:
- Flood (per occurrence and aggregate)
- Earthquake
- Equipment Breakdown
- Ordinance or Law (Coverage A, B, C)
- Spoilage
- Business Income Extended Period (days)
- Sign Coverage
- Accounts Receivable
- Valuable Papers
- Fine Arts
- Newly Acquired Property
- Transit
- Debris Removal
- Pollutant Cleanup
- Utility Services (Direct Damage and Time Element)
- Green Building
- Sewer/Drain Backup
- Water Damage
- Mold/Fungi
- Electronic Data
- Brands and Labels
- Civil/Military Authority
- Ingress/Egress
- Service Interruption
- Contingent Business Income

Rules:
- Extract EVERY sublimit with its dollar amount or status (Included, Excluded, NOT COVERED)
- Include deductibles for each sublimit if shown
- If a sublimit has different per-occurrence and aggregate limits, include both
- Mark excluded coverages as "Excluded" or "NOT COVERED"
- Include the ACTUAL dollar amounts, not just "Included"

Return a JSON object:
{{"additional_coverages": [{{"description": "Coverage name", "limit": "$X or Excluded", "deductible": "$X or N/A"}}]}}

DOCUMENT TEXT:
{relevant_text}"""
        
        try:
            response = _create_with_room(
                model=PASS_MODEL,
                messages=[
                    {"role": "system", "content": "You are an expert at extracting property insurance sublimits and extensions of coverage. Extract every sublimit with its exact dollar amount."},
                    {"role": "user", "content": prompt}
                ],
                response_format={"type": "json_object"},
                max_completion_tokens=8000
            )
            result = json.loads(response.choices[0].message.content)
            
            sublimits = result.get("additional_coverages", [])
            if sublimits and isinstance(sublimits, list) and len(sublimits) > len(ac or []):
                prop["additional_coverages"] = sublimits
                logger.info(f"Pass 4: Extracted {len(sublimits)} sublimits for property (was {len(ac or [])}")
            else:
                logger.info(f"Pass 4: Focused extraction found {len(sublimits) if sublimits else 0} sublimits (not better than existing {len(ac or [])})")
            
        except Exception as e:
            logger.error(f"Pass 4 sublimits extraction failed: {e}")
        
        return data

    def apply_adjustments(self, data: dict, instructions: str) -> dict:
        """
        Apply user corrections/adjustments to the extracted data using GPT.
        This is a synchronous wrapper; the caller should use asyncio.to_thread.
        """
        import asyncio

        loop = asyncio.new_event_loop()
        try:
            return loop.run_until_complete(apply_corrections(data, instructions))
        finally:
            loop.close()
