"""Regression checks for the OpenAI client the proposal generator builds.

Run from the repo root:  python3 tests/openai_client_test.py
No network and no API calls: the client is only constructed.

Why (Dec 19 2026): every extraction failed with
    Invalid timeout: expected a number, `None`, a tuple or `httpx2.Timeout`, got <class 'httpx.Timeout'>
The OpenAI library moved from httpx to httpx2 (2.47.0, July 2026) and httpx2 2.17.0 (Nov 30 2026)
stopped accepting the older library's Timeout object. proposal_extractor built its timeout with
`import httpx`, which still imports on the server because python-telegram-bot installs it, and
requirements.txt left `openai` open, so the first fresh install after Nov 30 broke the client.
"""
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ["OPENAI_API_KEY"] = "sk-test-not-a-real-key"

import openai  # noqa: E402

import proposal_extractor as pe  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        print(f"FAIL: {msg}")
        sys.exit(1)
    PASS += 1


# --- the client builds with whatever library is installed -------------------------------------
pe._client = None
client = pe._get_openai_client()
t = client.timeout
check(isinstance(t, openai.Timeout), f"the timeout is the library's own class: {type(t)}")
check(t.read == 600.0 and t.connect == 30.0, f"10 minutes to read, 30 seconds to connect: {t}")
check(pe._get_openai_client() is client, "the client is built once")
check(hasattr(client.chat.completions, "create"), "chat.completions.create is there")

# the object handed to the client comes from the library the client itself uses
lib = type(openai.Timeout(1.0)).__module__.split(".")[0]
check(type(pe._openai_timeout()).__module__.split(".")[0] == lib, f"timeout built from {lib}, the client's own HTTP library")

# --- the mistake that broke production is not in the file -------------------------------------
src = open(os.path.join(ROOT, "proposal_extractor.py")).read()
code = "\n".join(ln for ln in src.split("\n") if not ln.strip().startswith(("#", '"', "`")))
check(not re.search(r"^\s*(?:import httpx\b|from httpx\b)", code, re.M), "proposal_extractor does not import an HTTP library itself")
check("httpx.Timeout(" not in code and "httpx2.Timeout(" not in code, "no HTTP library's Timeout is built directly")

# --- a library that refuses the timeout object still gets a working client --------------------
calls = []


class _Picky:
    """Stands in for a future library that takes only a number."""
    def __init__(self, api_key=None, timeout=None, **kw):
        calls.append(timeout)
        if not isinstance(timeout, (int, float)):
            raise TypeError("Invalid timeout: expected a number")
        self.timeout = timeout


_real = pe.OpenAI
pe.OpenAI, pe._client = _Picky, None
try:
    fallback = pe._get_openai_client()
finally:
    pe.OpenAI, pe._client = _real, None
check(len(calls) == 2 and calls[1] == 600.0 and fallback.timeout == 600.0, f"falls back to a plain 600 seconds: {calls}")

# --- no key is still a clear error ------------------------------------------------------------
saved = os.environ.pop("OPENAI_API_KEY")
pe._client = None
try:
    pe._get_openai_client()
    check(False, "a missing key must raise")
except RuntimeError as e:
    check("OPENAI_API_KEY" in str(e), str(e))
finally:
    os.environ["OPENAI_API_KEY"] = saved
    pe._client = None

# --- the two libraries are pinned -------------------------------------------------------------
req = [ln.strip() for ln in open(os.path.join(ROOT, "requirements.txt")) if ln.strip() and not ln.strip().startswith("#")]
pins = {re.split(r"[=<>!~ ]", ln, 1)[0].lower(): ln for ln in req}
check(re.fullmatch(r"openai==\d+\.\d+\.\d+", pins.get("openai", "")), f"openai is pinned to one version: {pins.get('openai')}")
check(re.fullmatch(r"httpx2==\d+\.\d+\.\d+", pins.get("httpx2", "")), f"httpx2 is pinned to one version: {pins.get('httpx2')}")

print(f"openai_client_test: {PASS} checks passed (openai {openai.__version__})")
