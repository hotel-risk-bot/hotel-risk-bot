"""Regression checks for the main extraction call: room to answer, and a second read.

Run from the repo root:  python3 tests/extraction_reply_test.py
No network and no API calls: the OpenAI client is replaced by a scripted stand-in.

Why (Dec 19 2026, HOS Management, 7 quotes): the model worked for 8 min 15 s and returned
nothing ("GPT response: 0 chars, finish_reason=length"); the page showed "Failed to parse
extraction results: Expecting value: line 1 column 1 (char 0)". max_completion_tokens (32,000)
counts the model's thinking as well as its answer, and this submission used all of it thinking.
"""
import os
import sys
import types
from types import SimpleNamespace as NS

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ["OPENAI_API_KEY"] = "sk-test-not-a-real-key"
os.environ["EXTRACT_RESEND_PAUSE_SECONDS"] = "0"
for _k in ("EXTRACT_REASONING_EFFORT", "EXTRACT_MAX_COMPLETION_TOKENS", "EXTRACT_FIRST_TRY_SECONDS", "EXTRACT_RETRY_SECONDS"):
    os.environ.pop(_k, None)
if "openai" not in sys.modules:
    try:
        import openai  # noqa: F401
    except Exception:
        _m = types.ModuleType("openai")
        _m.OpenAI = object
        sys.modules["openai"] = _m

import proposal_extractor as pe  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        print(f"FAIL: {msg}")
        sys.exit(1)
    PASS += 1


class TimedOut(Exception):
    pass


class Refused(Exception):
    pass


class Busy(Exception):
    pass


pe._openai_error = lambda name: {"APITimeoutError": TimedOut, "BadRequestError": Refused, "RateLimitError": Busy}.get(name, ())


def reply(text, finish="stop", used=1000, thinking=200):
    return NS(choices=[NS(message=NS(content=text), finish_reason=finish)],
              usage=NS(completion_tokens=used, completion_tokens_details=NS(reasoning_tokens=thinking)))


class Client:
    """Hands back the scripted replies in order and records what it was sent."""
    def __init__(self, *script):
        self.script, self.calls, self.options = list(script), [], []
        self.chat = NS(completions=NS(create=self._create))

    def with_options(self, **kw):
        self.options.append(kw)
        return self

    def _create(self, **kw):
        self.calls.append(dict(kw))
        item = self.script.pop(0)
        if isinstance(item, Exception):
            raise item
        return item


def run(*script, what="7 files, 150,003 characters sent"):
    client, said = Client(*script), []
    pe._get_openai_client = lambda: client
    try:
        out = pe._main_extraction_reply([{"role": "user", "content": "x"}], what=what, progress=said.append)
    except pe.ExtractionReplyError as e:
        out = e
    return out, client, said


def wait_of(opt):
    t = opt["timeout"]
    return getattr(t, "read", t)


GOOD = '{"coverages": {}}'

# --- a normal run: one request, sent as before apart from the higher ceiling ------------------
out, c, said = run(reply(GOOD))
check(out == (GOOD, "stop"), out)
check(len(c.calls) == 1 and said == [], "one request, nothing to tell the user")
k = c.calls[0]
check(sorted(k) == ["max_completion_tokens", "messages", "model", "response_format"], f"no new parameters on a normal run: {sorted(k)}")
check(k["max_completion_tokens"] == 64000 and k["response_format"] == {"type": "json_object"}, k["max_completion_tokens"])
check(wait_of(c.options[0]) == 600 and c.options[0]["max_retries"] == 0, f"10 minutes, no automatic resend: {c.options[0]}")

# --- the HOS Management failure: all thinking, no answer -> read again at low effort ----------
out, c, said = run(reply("", finish="length", used=64000, thinking=64000), reply(GOOD))
check(out == (GOOD, "stop"), f"second read returns the answer: {out}")
check(len(c.calls) == 2 and "reasoning_effort" not in c.calls[0] and c.calls[1]["reasoning_effort"] == "low", "second read is at low effort")
check(c.calls[1]["max_completion_tokens"] == 64000 and wait_of(c.options[1]) == 1200, "same allowance, 20 minutes")
check(len(said) == 1 and "wrote nothing" in said[0] and "faster mode" in said[0] and "20 more minutes" in said[0], said)

# an answer cut off part-way is not parsed as it stands
out, c, said = run(reply('{"coverages": {"property": {"carr', finish="length"), reply(GOOD))
check(out == (GOOD, "stop") and "part-way through the answer" in said[0], f"{out} {said}")

# no reply within the first 10 minutes
out, c, said = run(TimedOut("Request timed out."), reply(GOOD))
check(out == (GOOD, "stop") and len(c.calls) == 2 and "took longer than 10 minutes" in said[0], f"{out} {said}")

# an empty answer that was not cut off (content None)
out, c, said = run(reply(None), reply(GOOD))
check(out == (GOOD, "stop") and "came back empty" in said[0], f"{out} {said}")

# --- neither read finishes: a message a person can act on -------------------------------------
out, c, said = run(reply("", finish="length"), TimedOut("Request timed out."))
check(isinstance(out, pe.ExtractionReplyError), out)
msg = str(out)
check("7 files, 150,003 characters sent" in msg and "Read 1: used its whole 64,000-token allowance thinking" in msg
      and "read 2: took longer than 20 minutes" in msg and "Click Extract & Analyze to try again" in msg, msg)
check("Expecting value" not in msg and "line 1 column 1" not in msg, "no parser jargon")
check(len(c.calls) == 2, "two reads and no more")

# --- a model that refuses a setting still gets asked -------------------------------------------
out, c, said = run(reply("", finish="length"), Refused("Unsupported parameter: 'reasoning_effort' is not supported with this model."), reply(GOOD))
check(out == (GOOD, "stop") and len(c.calls) == 3 and "reasoning_effort" in c.calls[1] and "reasoning_effort" not in c.calls[2],
      "resent without reasoning_effort")
out, c, said = run(Refused("max_completion_tokens is too large: 64000. This model supports at most 32768 completion tokens."), reply(GOOD))
check(out == (GOOD, "stop") and [x["max_completion_tokens"] for x in c.calls] == [64000, 32000] and said == [],
      "resent with the old allowance")
out, c, said = run(Busy("Rate limit reached"), reply(GOOD))
check(out == (GOOD, "stop") and len(c.calls) == 2 and "reasoning_effort" not in c.calls[1], "a busy signal is resent once, as it was")
try:
    run(Busy("Rate limit reached"), Busy("Rate limit reached"), reply(GOOD))
    check(False, "a second busy signal must surface")
except Busy:
    check(True, "")
try:
    run(ValueError("something else"))
    check(False, "an unrelated error must surface")
except ValueError:
    check(True, "")

# --- fast mode from the start, when set on Railway ---------------------------------------------
pe.EXTRACT_REASONING_EFFORT = "low"
out, c, said = run(reply("", finish="length"))
check(isinstance(out, pe.ExtractionReplyError) and len(c.calls) == 1 and c.calls[0]["reasoning_effort"] == "low"
      and wait_of(c.options[0]) == 1200, "one read at low effort with the long wait")
pe.EXTRACT_REASONING_EFFORT = ""

# --- structure_insurance_data hands the page a sentence, not a parser error --------------------
ex = pe.ProposalExtractor()
items = [{"filename": "Quote.pdf", "text": "Commercial General Liability quote\nPremium $1,000"}]
seen = {}


def _fails(messages, what="", progress=None):
    seen["what"], seen["progress"] = what, progress
    raise pe.ExtractionReplyError("The AI could not finish reading this submission (1 file). Nothing was extracted.")


pe._main_extraction_reply = _fails
told = []
res = ex.structure_insurance_data(items, [], "Test LLC", progress=told.append)
check(res == {"error": "The AI could not finish reading this submission (1 file). Nothing was extracted."}, res)
check(seen["what"].startswith("1 file, ") and seen["progress"] is not None, f"file count and progress passed down: {seen}")
pe._main_extraction_reply = lambda messages, what="", progress=None: ("I'm sorry, I can't help with that.", "stop")
res = ex.structure_insurance_data(items, [], "Test LLC")
check("could not be read" in res.get("error", "") and "Click Extract & Analyze" in res["error"], res)

# --- the page waits long enough for a second read ---------------------------------------------
html = open(os.path.join(ROOT, "templates", "proposal_web.html")).read()
import re  # noqa: E402
m = re.search(r"const maxPolls = (\d+);", html)
worst = (pe.EXTRACT_FIRST_TRY_SECONDS + pe.EXTRACT_RETRY_SECONDS) / 5
check(m and int(m.group(1)) > worst, f"page polls {m and m.group(1)} times at 5s; two reads can take {worst:.0f}")
check("timed out after 10 minutes" not in html, "the 10-minute message is gone")

print(f"extraction_reply_test: {PASS} checks passed")
