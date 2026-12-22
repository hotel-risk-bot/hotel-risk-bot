"""GL and auto deductibles reach the proposal whichever model read the quote (gpt-6.2-sol test, Dec 21 2026).

Run from the repo root:  python3 tests/deductible_fill_test.py
Self-contained: coverage data in the two shapes the live runs returned. No OpenAI calls.

gpt-6.1-sol returned a `deductibles` list for general liability and commercial auto although the
prompt's schema named it for property only. gpt-6.2-sol returns what the schema names: on the
same quotes the GL "Deductibles" table (Kinsale: $5,000 and Employee Benefits $5K; Southlake:
liquor, workplace violence, pollution, business interruption) and every vehicle's comprehensive
and collision deductible were gone from the proposal.

  * the prompt names `deductibles` for general liability and commercial auto, and says where a
    coverage extension's limit goes
  * deductible_fill rebuilds the list from the extraction's own fields when it is still missing
  * a list the model returned is never touched
"""
import copy
import os
import re
import sys
import tempfile
import types

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
if "openai" not in sys.modules:
    try:
        import openai  # noqa: F401
    except Exception:
        _m = types.ModuleType("openai")
        _m.OpenAI = object
        sys.modules["openai"] = _m

import docx  # noqa: E402

import deductible_fill as df  # noqa: E402
import proposal_extractor as pe  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── the prompt asks for the fields ─────────────────────────────────────────────────────────
PROMPT = pe.EXTRACTION_USER_PROMPT


def schema_block(key):
    m = re.search(r'^    "%s": \{\{\n(.*?)^    \}\}' % re.escape(key), PROMPT, re.S | re.M)
    return m.group(1) if m else ""


gl_block, auto_block = schema_block("general_liability"), schema_block("commercial_auto")
check(gl_block and auto_block, "schema blocks found")
check('"deductibles": [' in gl_block, "general liability schema names the deductibles list")
check('"gl_deductible"' in gl_block, "the one-line GL deductible is still asked for")
check('"deductibles": [' in auto_block, "commercial auto schema names the deductibles list")
check('"comprehensive_deductible"' in auto_block and '"collision_deductible"' in auto_block,
      "vehicle rows carry their comprehensive and collision deductible")
for key in ("property", "excess_property", "equipment_breakdown"):
    check('"deductibles": [' in schema_block(key), f"{key} schema still names deductibles")
check('For General Liability "deductibles": list EVERY deductible' in PROMPT, "GL deductibles rule")
check('For Commercial Auto "deductibles": list every deductible' in PROMPT, "auto deductibles rule")
check('"limits" versus "additional_coverages"' in PROMPT and 'is NOT repeated in "limits"' in PROMPT,
      "rule for where a coverage extension's limit goes")
check("Extract ALL liability limits listed on the quote, not just the standard 6 CGL limits" in PROMPT,
      "the all-limits rule is kept")
formatted = PROMPT.format(document_text="QUOTE TEXT")
check("QUOTE TEXT" in formatted and '{"description": "Liquor Liability", "amount": "$X Each Common Cause"}' in formatted,
      "the prompt still formats and the new rows print as JSON")

# ── general liability ──────────────────────────────────────────────────────────────────────
# Southlake / Downtown Ocala as gpt-6.2-sol returned it: no deductibles list
southlake = {
    "carrier": "SOUTHLAKE SPECIALTY INSURANCE COMPANY", "premium": 63106, "total_premium": 66439.77,
    "gl_deductible": "$2,500 Per Occurrence; Deductible Applies to BIPD",
    "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}],
    "additional_coverages": [
        {"description": "Liquor Liability", "limit": "$1,000,000 Each Common Cause", "deductible": "$2,500 Common Cause"},
        {"description": "Premises Pollution Liability", "limit": "$100,000", "deductible": "$0"},
        {"description": "Business Interruption and Extra Expense", "limit": "$10,000", "deductible": "3 days"},
        {"description": "Workplace Violence", "limit": "$300,000", "retention": "$5,000"},
        {"description": "Funeral Assistance", "limit": "$5,000", "deductible": "None"},
        {"description": "Innkeepers Liability", "limit": "$1,000 / $25,000", "deductible": ""},
        {"description": "Contractor's Pollution Legal Liability", "limit": "Not Covered", "deductible": "N/A"},
        "GL (CPC) Hired and Non-Owned Auto Liability",
    ],
}
data = {"coverages": {"general_liability": copy.deepcopy(southlake)}}
done = df.fill_missing_deductibles(data)
g = data["coverages"]["general_liability"]
check(done == [("general_liability", 5)], done)
check(g["deductibles"] == [
    {"description": "General Liability", "amount": "$2,500 Per Occurrence; Deductible Applies to BIPD"},
    {"description": "Liquor Liability", "amount": "$2,500 Common Cause"},
    {"description": "Premises Pollution Liability", "amount": "$0"},
    {"description": "Business Interruption and Extra Expense", "amount": "3 days"},
    {"description": "Workplace Violence", "amount": "$5,000"},
], g["deductibles"])
check(g["deductibles_source"] == "gl_deductible and additional coverages", g.get("deductibles_source"))
check(g["gl_deductible"] == southlake["gl_deductible"] and g["additional_coverages"] == southlake["additional_coverages"],
      "nothing else on the coverage changes")
check(df.fill_missing_deductibles(data) == [], "second pass does nothing")

# a list the model returned is left alone (gpt-6.1-sol, Kinsale)
kinsale_61 = {"carrier": "Kinsale Insurance Company", "gl_deductible": "$5,000 General Liability Per Occurrence",
              "deductibles": [{"amount": "$5,000", "description": "General Liability Per Occurrence"},
                              {"amount": "$5K", "application": "Each employee", "description": "Employee Benefits Liability"}],
              "additional_coverages": [{"description": "Stop Gap", "limit": "$1,000,000", "deductible": "$1,000"}]}
d61 = {"coverages": {"general_liability": copy.deepcopy(kinsale_61)}}
check(df.fill_missing_deductibles(d61) == [] and d61["coverages"]["general_liability"] == kinsale_61,
      "a returned list is never touched")

# only the one GL deductible: it already prints on the Deductible line, no one-row table
only_main = {"coverages": {"general_liability": {"carrier": "Kinsale", "gl_deductible": "$5,000 Per Occurrence",
                                                 "additional_coverages": [{"description": "Stop Gap", "limit": "$1,000,000"}]}}}
check(df.fill_missing_deductibles(only_main) == [] and "deductibles" not in only_main["coverages"]["general_liability"],
      "the GL deductible alone does not make a table")
zero_main = {"coverages": {"general_liability": {"carrier": "X", "gl_deductible": "$0",
                                                 "additional_coverages": [{"description": "Liquor Liability", "deductible": "$1,000"}]}}}
df.fill_missing_deductibles(zero_main)
check(zero_main["coverages"]["general_liability"]["deductibles"] == [{"description": "Liquor Liability", "amount": "$1,000"}],
      "a $0 GL deductible adds no row of its own")
empty_list = {"coverages": {"general_liability": dict(copy.deepcopy(southlake), deductibles=[])}}
check(df.fill_missing_deductibles(empty_list) == [("general_liability", 5)], "an empty list counts as missing")
blank_rows = {"coverages": {"general_liability": dict(copy.deepcopy(southlake), deductibles=[{"description": "", "amount": ""}])}}
check(df.fill_missing_deductibles(blank_rows) == [("general_liability", 5)], "a list of blank rows counts as missing")
alt = {"coverages": {"general_liability_alt_1": copy.deepcopy(southlake), "umbrella": {"carrier": "K", "gl_deductible": "$1"},
                     "property": {"carrier": "S", "additional_coverages": [{"description": "Flood", "deductible": "$50,000"}]}}}
check(df.fill_missing_deductibles(alt) == [("general_liability_alt_1", 5)], "second GL quote filled; other lines left alone")
check("deductibles" not in alt["coverages"]["property"] and "deductibles" not in alt["coverages"]["umbrella"], "property and umbrella untouched")

# ── commercial auto ────────────────────────────────────────────────────────────────────────
auto_62 = {"carrier": "Progressive Express Ins Company", "premium": 36031, "total_premium": 36181,
           "limits": [{"description": "Liability To Others", "limit": "$1,000,000 combined single limit"}],
           "vehicle_schedule": [
               {"year": "2019", "make": "TOYOTA", "model": "4RUNNER", "vin": "JTEBU5JR0K5000001", "garage_location": "32073",
                "comprehensive_deductible": "$1,000", "collision_deductible": "$1,000", "roadside_deductible": "$0"},
               {"year": "2022", "make": "FORD", "model": "TRANSIT", "vin": "1FBAX2C80NKA00002", "number": 2,
                "comprehensive_deductible": "$5,000", "collision_deductible": "$5,000"},
               {"year": "2015", "make": "CHEVROLET", "model": "EXPRESS", "vin": "1GAZGPFG5F1000003",
                "comprehensive_deductible": "N/A", "collision_deductible": None},
               "2010 trailer",
           ]}
da = {"coverages": {"commercial_auto": copy.deepcopy(auto_62)}}
check(df.fill_missing_deductibles(da) == [("commercial_auto", 4)], "four deductibles on two vehicles")
check(da["coverages"]["commercial_auto"]["deductibles"] == [
    {"description": "Vehicle 1 (2019 TOYOTA 4RUNNER) - Comprehensive", "amount": "$1,000"},
    {"description": "Vehicle 1 (2019 TOYOTA 4RUNNER) - Collision", "amount": "$1,000"},
    {"description": "Vehicle 2 (2022 FORD TRANSIT) - Comprehensive", "amount": "$5,000"},
    {"description": "Vehicle 2 (2022 FORD TRANSIT) - Collision", "amount": "$5,000"},
], da["coverages"]["commercial_auto"]["deductibles"])
check(da["coverages"]["commercial_auto"]["deductibles_source"] == "vehicle schedule", "source noted")
check(da["coverages"]["commercial_auto"]["vehicle_schedule"] == auto_62["vehicle_schedule"], "vehicle rows unchanged")
no_ded = {"coverages": {"commercial_auto": {"carrier": "P", "vehicle_schedule": [{"year": "2019", "make": "TOYOTA", "vin": "X"}]}}}
check(df.fill_missing_deductibles(no_ded) == [] and "deductibles" not in no_ded["coverages"]["commercial_auto"],
      "vehicle rows without deductibles: nothing invented")
auto_61 = dict(copy.deepcopy(auto_62), deductibles=[{"amount": "$0", "description": "Basic Personal Injury Protection"}])
d_a61 = {"coverages": {"commercial_auto": copy.deepcopy(auto_61)}}
check(df.fill_missing_deductibles(d_a61) == [] and d_a61["coverages"]["commercial_auto"] == auto_61, "a returned auto list is never touched")

for junk in (None, {}, {"coverages": None}, {"coverages": []}, {"coverages": {"general_liability": None, "commercial_auto": "x"}}):
    check(df.fill_missing_deductibles(junk) == [], f"junk input is ignored: {junk!r}")


# ── the proposal prints them ───────────────────────────────────────────────────────────────
def build(data):
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "p.docx")
        pg.generate_proposal(copy.deepcopy(data), out)
        return docx.Document(out)


def tables(doc, *header):
    out = []
    for t in doc.tables:
        if [c.text.strip() for c in t.rows[0].cells][:len(header)] == list(header):
            out.append([[c.text.strip() for c in r.cells] for r in t.rows])
    return out


def account(gl, auto):
    return {"client_name": "Test Hotel LLC", "client_info": {"named_insured": "Test Hotel LLC"},
            "named_insureds": ["Test Hotel LLC"],
            "locations": [{"number": "1", "name": "Test Hotel", "address": "1 Main St", "city": "Ocala", "state": "FL", "tiv": 0}],
            "coverages": {"general_liability": dict(gl, forms_endorsements=[], subjectivities=[]),
                          "commercial_auto": dict(auto, forms_endorsements=[], subjectivities=[])},
            "payment_options": [], "warnings": [], "expiring_premiums": {}, "expiring_details": {}}


doc62 = build(account(southlake, auto_62))
ded = tables(doc62, "Peril", "Deductible")
check(len(ded) == 2, f"a Deductibles table in the GL section and one in the auto section: {len(ded)}")
gl_tab = [r for t in ded for r in t[1:] if r[0] in ("General Liability", "Liquor Liability", "Workplace Violence")]
check(["Liquor Liability", "$2,500 Common Cause"] in gl_tab and ["Workplace Violence", "$5,000"] in gl_tab
      and ["General Liability", "$2,500 Per Occurrence; Deductible Applies to BIPD"] in gl_tab, gl_tab)
auto_tab = [r for t in ded for r in t[1:] if r[0].startswith("Vehicle")]
check(["vehicle 2 (2022 ford transit) - collision", "$5,000"] in [[r[0].lower(), r[1]] for r in auto_tab]
      and len(auto_tab) == 4, auto_tab)

# what gpt-6.1-sol returned prints exactly as it did
doc61 = build(account(kinsale_61, auto_61))
ded61 = tables(doc61, "Peril", "Deductible")
rows61 = [r for t in ded61 for r in t[1:]]
check(rows61 == [["General Liability Per Occurrence", "$5,000"], ["Employee Benefits Liability", "$5K"],
                 ["Basic Personal Injury Protection", "$0"]], rows61)

# ── a returned list keeps its deductibles and loses the rows that only say Not Covered ─────────
# gpt-6.2-sol on the live generator, Dec 22 2026 (Southlake GL, Downtown Ocala): nine rows, two of them
# coverage parts the quote does not include.
LIVE_ROWS = [
    {"amount": "$2,500 Per Occurrence", "description": "General Liability - BIPD"},
    {"amount": "$2,500 Common Cause", "description": "Liquor Liability"},
    {"amount": "$5,000 Per Claim/ Incident/ Loss", "description": "Breach Response"},
    {"amount": "$5,000 Each Claim or incident", "description": "Employment Practices Liability"},
    {"amount": "Not Covered", "description": "Contractor\u2019s Pollution Legal Liability Insurance Deductible for Each \u201cPollution Condition\u201d"},
    {"amount": "Not Covered", "description": "Professional Legal Liability Insurance Deductible for Each \u201cProfessional Loss\u201d"},
    {"amount": "$0 for Each \u201cPollution Condition\u201d", "description": "Premises Pollution Legal Liability Insurance"},
    {"amount": "3 days", "description": "\u201cBusiness Interruption\u201d and \u201cExtra Expense\u201d \u201cDeductible Period\u201d"},
    {"amount": "$5,000 Per Claim/ Incident/ Loss", "description": "Workplace Violence"},
]
live = {"coverages": {"general_liability": {"carrier": "Southlake Specialty Insurance Company", "gl_deductible": "$2,500 Per Occurrence",
                                            "deductibles": copy.deepcopy(LIVE_ROWS)},
                      "property": {"carrier": "Starr", "deductibles": [{"description": "Flood", "amount": "Not Covered"}]}}}
df.fill_missing_deductibles(live)
kept = live["coverages"]["general_liability"]["deductibles"]
check(len(kept) == 7 and not any(r["amount"] == "Not Covered" for r in kept), f"two Not Covered rows left off: {kept}")
check([r["description"] for r in kept] == [r["description"] for r in LIVE_ROWS if r["amount"] != "Not Covered"], "the others in the printed order")
check(any(r["amount"].startswith("$0 for Each") for r in kept) and any(r["amount"] == "3 days" for r in kept),
      "a $0 deductible and a waiting period the model returned stay")
check("deductibles_source" not in live["coverages"]["general_liability"], "a returned list is not marked as rebuilt")
check(live["coverages"]["property"]["deductibles"] == [{"description": "Flood", "amount": "Not Covered"}],
      "property lines are not touched here (they have their own rule)")
again = copy.deepcopy(live)
df.fill_missing_deductibles(again)
check(again == live, "running it twice changes nothing")
for word in ("Excluded", "not covered.", "N/A", "Not Applicable"):
    c = {"coverages": {"commercial_auto": {"deductibles": [{"description": "Vehicle 1 - Collision", "amount": "$1,000"},
                                                             {"description": "Vehicle 2 - Collision", "amount": word}]}}}
    df.fill_missing_deductibles(c)
    check(c["coverages"]["commercial_auto"]["deductibles"] == [{"description": "Vehicle 1 - Collision", "amount": "$1,000"}], word)
c = {"coverages": {"general_liability": {"deductibles": [{"description": "Pollution", "amount": "Not Covered unless endorsed - $5,000"}]}}}
df.fill_missing_deductibles(c)
check(len(c["coverages"]["general_liability"]["deductibles"]) == 1, "an amount that says more than Not Covered stays")
only = {"coverages": {"general_liability": {"gl_deductible": "$2,500 Per Occurrence",
                                            "deductibles": [{"description": "Professional", "amount": "Not Covered"}],
                                            "additional_coverages": [{"description": "Workplace Violence", "limit": "$300,000",
                                                                      "deductible": "$5,000"}]}}}
df.fill_missing_deductibles(only)
check([r["description"] for r in only["coverages"]["general_liability"]["deductibles"]] == ["General Liability", "Workplace Violence"],
      f"a list left empty is rebuilt from the extraction: {only['coverages']['general_liability']['deductibles']}")
prompt = open(os.path.join(ROOT, "proposal_extractor.py"), encoding="utf-8").read()
check('Leave out a line whose deductible is printed as "Not Covered" or "Excluded"' in prompt, "the prompt says so too")

# ── wiring ─────────────────────────────────────────────────────────────────────────────────
src = open(os.path.join(ROOT, "proposal_extractor.py"), encoding="utf-8").read()
gen = open(os.path.join(ROOT, "proposal_generator.py"), encoding="utf-8").read()
check("from deductible_fill import fill_missing_deductibles" in src, "runs after extraction")
check("from deductible_fill import fill_missing_deductibles" in gen
      and gen.index("fill_missing_deductibles(data)") < gen.index("doc = Document()"),
      "and again before the proposal is drawn, for sessions extracted earlier")

print(f"deductible_fill_test: {PASS} checks passed")
