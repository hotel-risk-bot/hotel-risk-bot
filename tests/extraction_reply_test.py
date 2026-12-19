"""Regression checks for the generator's JSON model calls: streamed, bounded, read again.

Run from the repo root:  python3 tests/extraction_reply_test.py
No network and no API calls: the OpenAI client is replaced by a scripted stand-in that streams.

Why (Dec 19 2026, HOS Management, 7 quotes, 22 locations):
  * 1:19 pm  the model worked 8 min 15 s and returned nothing ("0 chars, finish_reason=length"):
             max_completion_tokens counts thinking as well as the answer.
  * 1:45 pm  with more room and a second read at low effort, both reads waited in silence
             (600 s, then 1,200 s) and no answer ever arrived.
  * The 150,000-character input budget had cut five of the seven quotes from the end.
"""
import os
import re
import sys
import time
import types
from types import SimpleNamespace as NS

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ["OPENAI_API_KEY"] = "sk-test-not-a-real-key"
os.environ["EXTRACT_RESEND_PAUSE_SECONDS"] = "0"
for _k in ("EXTRACT_REASONING_EFFORT", "EXTRACT_MAX_COMPLETION_TOKENS", "EXTRACT_THINK_SECONDS", "EXTRACT_FIRST_TRY_SECONDS",
           "EXTRACT_RETRY_THINK_SECONDS", "EXTRACT_RETRY_SECONDS", "EXTRACT_SERVICE_TIER", "EXTRACT_MAX_INPUT_CHARS",
           "PASS_THINK_SECONDS", "PASS_TOTAL_SECONDS", "PASS_RETRY_THINK_SECONDS", "PASS_RETRY_TOTAL_SECONDS"):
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


# the shipped limits, before the tests shrink them to fractions of a second
SHIPPED_MAIN, SHIPPED_PASS = dict(pe._MAIN_LIMITS), dict(pe._PASS_LIMITS)
check(pe.EXTRACT_MAX_INPUT_CHARS == 400000, f"input budget: {pe.EXTRACT_MAX_INPUT_CHARS}")
check(pe.EXTRACT_MAX_COMPLETION_TOKENS == 100000, pe.EXTRACT_MAX_COMPLETION_TOKENS)
check(SHIPPED_MAIN == dict(think=300, total=900, retry_think=480, retry_total=1500), SHIPPED_MAIN)
check(max(SHIPPED_MAIN["think"], SHIPPED_MAIN["retry_think"]) < 540,
      "a read that has not started answering is stopped before the 9th minute of silence")
check(SHIPPED_PASS["retry_total"] <= 420 and SHIPPED_PASS["think"] <= 150, SHIPPED_PASS)

pe._MAIN_LIMITS = dict(think=0.25, total=0.9, retry_think=0.35, retry_total=1.2)
pe._PASS_LIMITS = dict(think=0.25, total=0.9, retry_think=0.35, retry_total=1.2)
pe._NOTE_EVERY_SECONDS = 0.05


class TimedOut(Exception):
    pass


class Refused(Exception):
    pass


class Busy(Exception):
    pass


pe._openai_error = lambda name: {"APITimeoutError": TimedOut, "BadRequestError": Refused, "RateLimitError": Busy}.get(name, ())


def stream(text, finish="stop", think=0.0, gap=0.0, pieces=4, used=1000, thinking=200, then=None):
    """A streamed reply: `think` seconds of silence, the text in `pieces`, then the finish and usage chunks."""
    def gen():
        if think:
            time.sleep(think)
        step = max(1, len(text) // pieces) if text else 1
        for i in range(0, len(text), step):
            if gap:
                time.sleep(gap)
            yield NS(choices=[NS(delta=NS(content=text[i:i + step]), finish_reason=None)], usage=None)
        if then is not None:
            raise then
        if finish is not None:
            yield NS(choices=[NS(delta=NS(content=None), finish_reason=finish)], usage=None)
        yield NS(choices=[], usage=NS(completion_tokens=used, completion_tokens_details=NS(reasoning_tokens=thinking)))
    return gen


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
        return item()


def run(*script, what="7 files, 194,270 characters sent"):
    client, said = Client(*script), []
    pe._get_openai_client = lambda: client
    try:
        out = pe._main_extraction_reply([{"role": "user", "content": "x"}], what=what, progress=said.append)
    except pe.ExtractionReplyError as e:
        out = e
    return out, client, said


GOOD = '{"coverages": {"property": {"carrier": "Starr"}}}'
second = lambda said: [m for m in said if m.startswith("Large submission: the first read")]

# --- a normal run: one streamed request, sent as before apart from "stream" and the ceiling ----
out, c, said = run(stream(GOOD))
check(out == (GOOD, "stop"), f"pieces joined in order: {out}")
check(len(c.calls) == 1 and second(said) == [], "one request, no second read")
k = c.calls[0]
check(sorted(k) == ["max_completion_tokens", "messages", "model", "response_format", "stream", "stream_options"], sorted(k))
check(k["stream"] is True and k["stream_options"] == {"include_usage": True} and k["max_completion_tokens"] == 100000, k)
check(c.options[0]["max_retries"] == 0, "no automatic resend")

# --- 1:19 pm: all thinking, no answer -----------------------------------------------------------
out, c, said = run(stream("", finish="length", used=100000, thinking=100000), stream(GOOD))
check(out == (GOOD, "stop") and len(c.calls) == 2, out)
check("reasoning_effort" not in c.calls[0] and c.calls[1]["reasoning_effort"] == "low", "second read is at low effort")
check("wrote nothing" in second(said)[0] and "faster mode" in second(said)[0], said)

# --- 1:45 pm: a read that never starts answering is stopped, not waited out ---------------------
t0 = time.monotonic()
out, c, said = run(stream(GOOD, think=30), stream(GOOD))
took = time.monotonic() - t0
check(out == (GOOD, "stop") and len(c.calls) == 2, out)
check(took < 3, f"stopped at the thinking limit, not after the 30 s the reply would have taken: {took:.1f}s")
check("thinking without starting its answer" in second(said)[0], said)

# an answer cut off part-way, a dropped connection, a reply too slow to finish
out, c, said = run(stream('{"coverages": {"property": {"carr', finish="length"), stream(GOOD))
check(out == (GOOD, "stop") and "part-way through the answer" in second(said)[0], f"{out} {said}")
out, c, said = run(stream('{"coverages": {"prop', finish=None), stream(GOOD))
check(out == (GOOD, "stop") and "lost its connection after 20 characters" in second(said)[0], f"{out} {said}")
out, c, said = run(stream("x" * 400, gap=0.1, pieces=40), stream(GOOD))
check(out == (GOOD, "stop") and "was still writing after" in second(said)[0] and "characters so far" in second(said)[0], f"{out} {said}")
out, c, said = run(stream("", think=0.05, then=TimedOut("Request timed out.")), stream(GOOD))
check(out == (GOOD, "stop") and "went silent" in second(said)[0], f"{out} {said}")
out, c, said = run(stream("", finish="stop"), stream(GOOD))
check(out == (GOOD, "stop") and "came back empty" in second(said)[0], f"{out} {said}")

# the page is told what is happening while it waits
out, c, said = run(stream(GOOD * 8, gap=0.06, pieces=8))
check(any(re.fullmatch(r"The AI is writing its answer: [\d,]+ characters so far", m) for m in said), said)
out, c, said = run(stream(GOOD, think=0.15))
check("The AI is reading the quotes" in said, said)

# --- neither read finishes: a sentence a person can act on --------------------------------------
out, c, said = run(stream(GOOD, think=30), stream(GOOD, think=30))
check(isinstance(out, pe.ExtractionReplyError) and len(c.calls) == 2, out)
msg = str(out)
check("7 files, 194,270 characters sent" in msg and "Read 1: spent" in msg and "read 2: spent" in msg
      and "Click Extract & Analyze to try again" in msg, msg)
check("Expecting value" not in msg and "line 1 column 1" not in msg, "no parser jargon")

# --- a model that refuses a setting is asked again without it -----------------------------------
out, c, said = run(stream("", finish="length"), Refused("Unsupported parameter: 'reasoning_effort' is not supported with this model."), stream(GOOD))
check(out == (GOOD, "stop") and len(c.calls) == 3 and "reasoning_effort" in c.calls[1] and "reasoning_effort" not in c.calls[2],
      "resent without reasoning_effort")
out, c, said = run(Refused("max_completion_tokens is too large: 100000. This model supports at most 32768."), stream(GOOD))
check(out == (GOOD, "stop") and [x["max_completion_tokens"] for x in c.calls] == [100000, 32000], "resent with the old allowance")
pe.EXTRACT_SERVICE_TIER = "fast"
out, c, said = run(stream(GOOD))
check(c.calls[0].get("service_tier") == "fast", "Fast mode is sent when it is switched on")
out, c, said = run(Refused("Invalid value for 'service_tier': 'fast' is not supported for this model."), stream(GOOD))
check(out == (GOOD, "stop") and "service_tier" in c.calls[0] and "service_tier" not in c.calls[1], "resent without the service tier")
pe.EXTRACT_SERVICE_TIER = ""
out, c, said = run(stream(GOOD))
check("service_tier" not in c.calls[0], "standard processing unless switched on")
out, c, said = run(Busy("Rate limit reached"), stream(GOOD))
check(out == (GOOD, "stop") and len(c.calls) == 2 and "reasoning_effort" not in c.calls[1], "a busy signal is resent once, as it was")
try:
    run(Busy("Rate limit reached"), Busy("Rate limit reached"), stream(GOOD))
    check(False, "a second busy signal must surface")
except Busy:
    check(True, "")
try:
    run(ValueError("something else"))
    check(False, "an unrelated error must surface")
except ValueError:
    check(True, "")

# --- the faster mode from the start, when set on Railway -----------------------------------------
pe.EXTRACT_REASONING_EFFORT = "low"
out, c, said = run(stream("", finish="length"))
check(isinstance(out, pe.ExtractionReplyError) and len(c.calls) == 1 and c.calls[0]["reasoning_effort"] == "low", "one read, at low effort")
pe.EXTRACT_REASONING_EFFORT = ""

# --- the later passes go through the same door ---------------------------------------------------


def _pass2_forms_extraction():
    return pe._create_with_room(model="m", messages=[{"role": "user", "content": "x"}],
                                response_format={"type": "json_object"}, max_completion_tokens=16000)


client = Client(stream("", finish="length"), stream('{"forms": []}'))
pe._get_openai_client = lambda: client
resp = _pass2_forms_extraction()
check(resp.choices[0].message.content == '{"forms": []}' and resp.choices[0].finish_reason == "stop", "a call site reads the reply as before")
check([x["max_completion_tokens"] for x in client.calls] == [16000, 32000] and client.calls[1]["reasoning_effort"] == "low",
      f"a pass that ran out is read again with twice the room: {[x['max_completion_tokens'] for x in client.calls]}")
client = Client(stream("", think=30), stream("", think=30))
pe._get_openai_client = lambda: client
t0 = time.monotonic()
try:
    _pass2_forms_extraction()
    check(False, "a pass with no answer must raise for its own handler")
except pe.ExtractionReplyError as e:
    check("_pass2_forms_extraction" in str(e) and len(e.problems) == 2 and time.monotonic() - t0 < 3, f"named, bounded: {e}")
src = open(os.path.join(ROOT, "proposal_extractor.py")).read()
direct = [m.start() for m in re.finditer(r"_get_openai_client\(\)\.chat\.completions\.create\(", src)]
owners = set()
for pos in direct:
    owners.add(re.findall(r"\n(?:async )?def (\w+)\(|\n    def (\w+)\(", src[:pos])[-1])
owners = {a or b for a, b in owners}
check(owners <= {"_ocr_image", "extract_and_structure_data", "_create_with_room"},
      f"only OCR and the old Telegram path still call the API directly: {owners}")

# --- the input budget: quotes are no longer cut at 150,000 characters ---------------------------
ex = pe.ProposalExtractor()
sent = {}


def _capture(messages, what="", progress=None):
    sent["text"], sent["what"], sent["progress"] = messages[1]["content"], what, progress
    raise pe.ExtractionReplyError("The AI could not finish reading this submission (test). Nothing was extracted.")


pe._main_extraction_reply = _capture
quotes = [{"filename": f"Quote {i}.pdf", "text": ("Commercial General Liability premium $1,000\n" * 660)[:27700] + f"END-OF-QUOTE-{i}"}
          for i in range(1, 8)]
res = ex.structure_insurance_data(quotes, [], "Test LLC", progress=lambda m: None)
check(res == {"error": "The AI could not finish reading this submission (test). Nothing was extracted."}, res)
check(all(f"END-OF-QUOTE-{i}" in sent["text"] for i in range(1, 8)), "seven quotes of about 28,000 characters each arrive whole")
check(sent["what"].startswith("7 files, ") and sent["progress"] is not None, f"file count and progress passed down: {sent['what']}")
huge = [{"filename": f"Big {i}.pdf", "text": ("x" * 99) + "\n" + ("Schedule of forms row\n" * 4600) + f"END-OF-BIG-{i}"} for i in range(1, 7)]
ex.structure_insurance_data(huge, [], "Test LLC")
doc_chars = sum(len(q["text"]) for q in huge)
check(doc_chars > 600000 and not all(f"END-OF-BIG-{i}" in sent["text"] for i in range(1, 7)), "a 600,000-character submission is still trimmed")
check(all(f"FILE: Big {i}.pdf" in sent["text"] for i in range(1, 7)), "and every file is still represented")
pe._main_extraction_reply = lambda messages, what="", progress=None: ("I'm sorry, I can't help with that.", "stop")
res = ex.structure_insurance_data(quotes[:1], [], "Test LLC")
check("could not be read" in res.get("error", "") and "Click Extract & Analyze" in res["error"], res)

# --- the page waits long enough for two reads and the checks ------------------------------------
html = open(os.path.join(ROOT, "templates", "proposal_web.html")).read()
m = re.search(r"const maxPolls = (\d+);", html)
worst = (SHIPPED_MAIN["total"] + SHIPPED_MAIN["retry_total"]) / 5
check(m and int(m.group(1)) > worst * 1.2, f"page polls {m and m.group(1)} times at 5s; two reads can take {worst:.0f}")

print(f"extraction_reply_test: {PASS} checks passed")
