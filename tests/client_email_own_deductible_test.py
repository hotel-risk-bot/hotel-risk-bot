"""The General Liability bullet of the client email states the general liability deductible only
(Stefan, Dec 23 2026, Holiday Inn Ocala: "why does it have waiting period under the liability
sectoin? i removed EPLI from coverages being presented so it should have removed this section in
email summary").

Run from the repo root:  python3 tests/client_email_own_deductible_test.py
No OpenAI calls: the model is replaced by a fake.

The Southlake package quote prints one deductible table for the whole package. The email read
all of it out under General Liability:

    General Liability deductibles are $2,500 per occurrence for bodily injury and property
    damage, $2,500 per claim or incident for employment practices liability, and $5,000 per
    claim, incident, or loss for breach response and workplace violence. Premises pollution has a
    $0 deductible per pollution condition, with a three-day deductible period for business
    interruption and extra expense.

Checked here:
  * the rows of the other coverage parts are not given to the model as General Liability
    deductibles, whether or not EPLI is a line in the proposal
  * a part that is its own line, taken out of that quote, states its row on its own line
  * a separate carrier's EPLI quote, an optional placeholder, or a line with its own deductible
    is not given the row
  * the liability line's own rows stay (assault and battery, liquor, employee benefits, hired
    and non-owned auto, a row with no label), and property keeps its waiting period
  * the screen says what was left out
"""
import copy
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("OPENAI_API_KEY", "test")

import logging  # noqa: E402
logging.disable(logging.CRITICAL)
import client_email as ce  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        raise AssertionError(msg)
    PASS += 1


class _FakeClient:
    reply = ""
    last_messages = None

    def __init__(self, **kw):
        self.chat = types.SimpleNamespace(completions=types.SimpleNamespace(create=self._create))

    def _create(self, **kw):
        _FakeClient.last_messages = kw["messages"]
        return types.SimpleNamespace(choices=[types.SimpleNamespace(
            message=types.SimpleNamespace(content=_FakeClient.reply))])


import openai  # noqa: E402
openai.OpenAI = _FakeClient

# The deductible table as the proposal printed it under General Liability
GL_DEDUCTIBLES = [
    {"description": "General Liability - BIPD", "amount": "$2,500 Per Occurrence"},
    {"description": "Breach Response", "amount": "$5,000 Per Claim/ Incident/ Loss"},
    {"description": "Employment Practices Liability", "amount": "$2,500 Each Claim or incident"},
    {"description": "Premises Pollution Legal Liability Insurance", "amount": "$0 for Each \u201cPollution Condition\u201d"},
    {"description": "\u201cBusiness Interruption\u201d and \u201cExtra Expense\u201d \u201cDeductible Period\u201d", "amount": "3 Days"},
    {"description": "Workplace Violence", "amount": "$5,000 Per Claim/ Incident/ Loss"},
]
GL_FORMS = [{"form_number": n, "description": d} for n, d in (
    ("CG 00 01 04/13", "Commercial General Liability Coverage Form"),
    ("EPL100 06 24", "EPLI Coverage Form"),
    ("CG 21 47 12/07", "Employment Related Practices Exclusion"),
    ("CG 21 65 12/04", "Total Pollution Exclusion With a Building Heating, Cooling and Dehumidifying"),
    ("GLF-117 04/24", "Communicable Disease Exclusion"))]
DATA = {
    "client_info": {"named_insured": "Sample Hotels LLC", "dba": "Holiday Inn Ocala"},
    "locations": [{"address": "3600 Southwest 38th Ave", "city": "Ocala", "state": "FL", "tiv": 21445000}],
    "coverages": {
        "property": {"carrier": "Starr Surplus Lines Insurance Company", "total_premium": 56768.62, "tiv": 21445000,
                     "deductibles": [{"description": "Off Premises Power", "amount": "48 hour(s) Waiting Period"},
                                     {"description": "Property Damage and Time Element Combined", "amount": "$10,000 per Occurrence"},
                                     {"description": "Water Damage", "amount": "$25,000 per Occurrence"}]},
        "general_liability": {"carrier": "Southlake Specialty Insurance Company", "premium": 51984, "total_premium": 55229.78,
                              "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"},
                                         {"description": "General Aggregate", "limit": "$2,000,000"}],
                              "deductibles": copy.deepcopy(GL_DEDUCTIBLES),
                              "forms_endorsements": GL_FORMS},
        "liquor_liability": {"carrier": "Southlake Specialty Insurance Company", "total_premium": 1238.64,
                             "embedded_in": "general_liability",
                             "limits": [{"description": "Each Common Cause Limit", "limit": "$1,000,000"}],
                             "deductibles": [{"description": "Liquor Liability", "amount": "$2,500 Common Cause"}]},
        "umbrella": {"carrier": "", "optional": True},
        "cyber": {"carrier": "", "optional": True},
        "flood": {"carrier": "", "optional": True},
        "pollution_liability": {"carrier": "", "optional": True},
    },
    "expiring_premiums": {"property": 63848, "general_liability": 55502},
}
PART_WORDS = ("Breach Response", "Employment Practices", "Pollution", "Business Interruption", "Extra Expense",
              "Deductible Period", "3 Days", "Workplace Violence")


def entry(ctx, key, where="coverages"):
    return next(c for c in ctx[where] if c["_key"] == key)


def facts(ctx):
    return ce._context_to_prompt(ctx)


def gl_fact_line(ctx):
    return next(ln for ln in facts(ctx).split("\n") if ln.startswith("- General Liability"))


# ---- 1. EPLI removed from the proposal (the account as Stefan sent it) ----
ctx = ce.build_email_context(copy.deepcopy(DATA), {"contact_first_name": "Danny"})
gl = entry(ctx, "general_liability")
check(gl["deductibles"] == ["General Liability - BIPD: $2,500 Per Occurrence"],
      f"General Liability states its own deductible only: {gl['deductibles']}")
check(gl["deductibles_left_out"] == [d["description"] for d in GL_DEDUCTIBLES[1:]],
      f"the five other rows are listed as left out: {gl.get('deductibles_left_out')}")
line = gl_fact_line(ctx)
check("deductibles General Liability - BIPD: $2,500 Per Occurrence" in line, f"the model is given the GL deductible: {line}")
for w in PART_WORDS:
    check(w not in line, f"'{w}' is not given to the model under General Liability: {line}")
check("Employment Practices Liability" not in facts(ctx).split("KEY EXCLUSION BULLETS")[0],
      "no employment practices deductible anywhere in the coverage facts")
check(not any(c["_key"] == "epli" for c in ctx["coverages"] + ctx["optional_coverages"]), "no EPLI line was made")

# the rest of the email facts are as they were
check(entry(ctx, "property")["deductibles"][0] == "Off Premises Power: 48 hour(s) Waiting Period",
      "the property waiting period stays in the property bullet")
check(len(entry(ctx, "property")["deductibles"]) == 3, "property deductibles untouched")
check("deductibles_left_out" not in entry(ctx, "property"), "nothing is left out of property")
check(entry(ctx, "liquor_liability")["deductibles"] == ["Liquor Liability: $2,500 Common Cause"], "liquor bullet unchanged")
check(any("Employment Related Practices" in x for x in gl["key_exclusions"]),
      "the CGL's employment related practices exclusion is still called out")
check(ctx["totals"]["dollar_change"] == "-$6,112.96" and ctx["totals"]["pct_change"] == "-5.1%",
      f"totals unchanged: {ctx['totals']}")
check(sorted(ctx["not_quoted"]) == sorted(["Umbrella/Excess", "Cyber", "Flood", "Pollution Liability"]),
      f"optional lines unchanged: {ctx['not_quoted']}")

# the draft goes through with those facts
_FakeClient.reply = """SUBJECT: x
BODY:
Hi Danny,

Attached, is the finalized proposal for Holiday Inn Ocala with a $6,112.96 decrease, or 5.1%, with $21,445,000 in total insured value.

The key points are:
- General Liability has a $2,500 deductible per occurrence for bodily injury and property damage.
- Liquor Liability has a $2,500 common cause deductible.

Stefan"""
out = ce.draft_email(ctx)
sent = "\n".join(m["content"] for m in _FakeClient.last_messages if m["role"] == "user")
sent_cov = sent.split("KEY EXCLUSION BULLETS")[0]
for w in ("Breach Response", "Employment Practices Liability", "Workplace Violence", "Deductible Period", "3 Days"):
    check(w not in sent_cov, f"'{w}' is not in the coverage facts sent to the model")
check("General Liability has a $2,500 deductible per occurrence" in out["body"], "the draft comes back")
check("Employment Related Practices" in out["body"], "the exclusion bullet is still put into the email")

# ---- 2. EPLI kept as its own line, taken out of the GL quote ----
d2 = copy.deepcopy(DATA)
d2["coverages"]["general_liability"]["total_premium"] = 54609.78
d2["coverages"]["epli"] = {"carrier": "Southlake Specialty Insurance Company", "premium": 620, "total_premium": 620,
                           "embedded_in": "general_liability", "carved_from": "general_liability",
                           "limits": [{"description": "EPL Limit of Liability", "limit": "$100,000"},
                                      {"description": "Retention Per Claim", "limit": "$2,500"}]}
c2 = ce.build_email_context(d2, {})
check(entry(c2, "general_liability")["deductibles"] == ["General Liability - BIPD: $2,500 Per Occurrence"],
      "with EPLI as its own line the GL bullet still states only its own deductible")
check(entry(c2, "epli")["deductibles"] == ["Employment Practices Liability: $2,500 Each Claim or incident"],
      f"the EPLI line states the employment practices deductible: {entry(c2, 'epli')['deductibles']}")
check("Employment Practices Liability" not in entry(c2, "general_liability")["deductibles_left_out"],
      "a row stated on its own line is not listed as left out")
check(len(entry(c2, "general_liability")["deductibles_left_out"]) == 4, "the other four rows are left out")
epli_line = next(ln for ln in facts(c2).split("\n") if ln.startswith("- EPLI"))
check("deductibles Employment Practices Liability: $2,500 Each Claim or incident" in epli_line, epli_line)
check("Employment Practices" not in gl_fact_line(c2), "and it is not under General Liability")

# only the embedded_in mark (the split before the premium check carved it)
d2b = copy.deepcopy(d2)
del d2b["coverages"]["epli"]["carved_from"]
check(entry(ce.build_email_context(d2b, {}), "epli")["deductibles"], "embedded_in alone places the row")

# an EPLI line that already states a deductible keeps its own
d3 = copy.deepcopy(d2)
d3["coverages"]["epli"]["deductibles"] = [{"description": "Retention", "amount": "$2,500 Each Claim"}]
c3 = ce.build_email_context(d3, {})
check(entry(c3, "epli")["deductibles"] == ["Retention: $2,500 Each Claim"], "an EPLI line with its own deductible keeps it")
check("Employment Practices Liability" in entry(c3, "general_liability")["deductibles_left_out"], "the GL row is then left out")

# another carrier's EPLI quote is not the package's EPL part
d4 = copy.deepcopy(DATA)
d4["coverages"]["epli"] = {"carrier": "Coalition Insurance Solutions", "total_premium": 4100,
                           "limits": [{"description": "EPL Aggregate", "limit": "$1,000,000"}]}
c4 = ce.build_email_context(d4, {})
check(entry(c4, "epli")["deductibles"] == [], "a separate EPLI quote is not given the package's deductible")
check("Employment Practices" not in gl_fact_line(c4), "and General Liability does not state it either")

# an optional placeholder is not a line of the proposal
d5 = copy.deepcopy(DATA)
d5["coverages"]["epli"] = {"carrier": "", "optional": True, "embedded_in": "general_liability"}
c5 = ce.build_email_context(d5, {})
check(not any(c["_key"] == "epli" and c.get("deductibles") for c in c5["coverages"] + c5["optional_coverages"]),
      "an optional EPLI placeholder is not given the row")

# breach response split out as a cyber line; workplace violence as its own line
d6 = copy.deepcopy(DATA)
d6["coverages"]["cyber"] = {"carrier": "Southlake Specialty Insurance Company", "total_premium": 98, "carved_from": "general_liability"}
d6["coverages"]["workplace_violence"] = {"carrier": "Southlake Specialty Insurance Company", "total_premium": 50,
                                         "carved_from": "general_liability"}
c6 = ce.build_email_context(d6, {})
check(entry(c6, "cyber")["deductibles"] == ["Breach Response: $5,000 Per Claim/ Incident/ Loss"], "cyber line states breach response")
check(entry(c6, "workplace_violence")["deductibles"] == ["Workplace Violence: $5,000 Per Claim/ Incident/ Loss"],
      "workplace violence line states its own")
check(len(entry(c6, "general_liability")["deductibles_left_out"]) == 3, "three rows left out")

# ---- 3. the liability line's own rows stay ----
d7 = copy.deepcopy(DATA)
own_rows = [
    {"description": "Bodily Injury and Property Damage", "amount": "$5,000 Per Occurrence"},
    {"description": "Assault & Battery", "amount": "$10,000 Per Claim"},
    {"description": "Liquor Liability", "amount": "$2,500"},
    {"description": "Employee Benefits Liability", "amount": "$1,000 Each Claim"},
    {"description": "Hired and Non-Owned Auto", "amount": "$1,000"},
    {"description": "Abuse or Molestation", "amount": "$5,000"},
    {"description": "Limited Pollution - Pool Chemicals", "amount": "$2,500"},
    {"description": "General Liability and Employment Practices", "amount": "$2,500 Each Claim"},
    {"amount": "$2,500 Per Occurrence"},
    "$1,000 per claim",
    "Innkeepers Liability: $500",
]
d7["coverages"]["general_liability"]["deductibles"] = own_rows
g7 = entry(ce.build_email_context(d7, {}), "general_liability")
check(len(g7["deductibles"]) == len(own_rows), f"every row of the liability line itself stays: {g7['deductibles']}")
check("deductibles_left_out" not in g7, "nothing is listed as left out")

# string rows and other spellings of the packaged parts
d8 = copy.deepcopy(DATA)
d8["coverages"]["general_liability"]["deductibles"] = [
    "BI/PD: $2,500 per occurrence", "EPLI: $5,000 each claim", "Employment-Related Practices Liability $2,500",
    {"peril": "Cyber Liability", "deductible": "$5,000"}, {"description": "Data Breach", "amount": "$1,000"},
    {"description": "Contractor's Pollution Legal Liability", "amount": "$5,000"},
    {"description": "Waiting Period", "amount": "8 hours"}, {"description": "Business Income", "amount": "72 hours"}]
g8 = entry(ce.build_email_context(d8, {}), "general_liability")
check(g8["deductibles"] == ["BI/PD: $2,500 per occurrence"], f"other spellings are left out too: {g8['deductibles']}")
check(len(g8["deductibles_left_out"]) == 7, g8["deductibles_left_out"])

# a second GL quote held as an option is read the same way
d9 = copy.deepcopy(DATA)
d9["coverages"]["general_liability_alt_1"] = {"carrier": "Southlake Specialty Insurance Company", "total_premium": 60000,
                                              "optional": True, "deductibles": copy.deepcopy(GL_DEDUCTIBLES)}
c9 = ce.build_email_context(d9, {})
check(entry(c9, "general_liability_alt_1", "optional_coverages")["deductibles"] == ["General Liability - BIPD: $2,500 Per Occurrence"],
      "an optional second GL quote states its own deductible only")

# other lines are not read this way: a time element row on property, a cyber policy's own rows
d10 = copy.deepcopy(DATA)
d10["coverages"]["cyber"] = {"carrier": "At-Bay", "total_premium": 3476.42,
                             "deductibles": [{"description": "Breach Response", "amount": "$5,000"},
                                             {"description": "Business Interruption Waiting Period", "amount": "8 hours"}]}
d10["coverages"]["equipment_breakdown"] = {"carrier": "Travelers", "total_premium": 900,
                                           "deductibles": [{"description": "Business Income", "amount": "24 hours"}]}
c10 = ce.build_email_context(d10, {})
check(len(entry(c10, "cyber")["deductibles"]) == 2, "a cyber policy keeps its own deductible rows")
check(entry(c10, "equipment_breakdown")["deductibles"] == ["Business Income: 24 hours"], "equipment breakdown keeps its waiting period")

# a coverage with no deductibles, or odd shapes, is harmless
d11 = copy.deepcopy(DATA)
d11["coverages"]["general_liability"]["deductibles"] = None
check(entry(ce.build_email_context(d11, {}), "general_liability")["deductibles"] == [], "no deductible table")
d11["coverages"]["general_liability"]["deductibles"] = [None, 5, {}, {"description": "Workplace Violence"}, ""]
check(entry(ce.build_email_context(d11, {}), "general_liability")["deductibles"] == [], "odd rows")

# ---- 4. the screen says what was left out ----
page = open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "templates", "proposal_web.html")).read()
check("deductibles_left_out" in page and "Left out of the " in page, "the email check box lists what was left out")
check("if (!lines.length && !leftOut.length)" in page, "the box shows for a left-out note alone")

print(f"client_email_own_deductible_test: {PASS} checks passed")
