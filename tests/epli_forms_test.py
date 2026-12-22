"""The EPLI section of a Southlake package lists only the employment practices forms
(Downtown Ocala LLC, Dec 22 2026).

Run from the repo root:  python3 tests/epli_forms_test.py
Self-contained: text in the layout the quote prints. No OpenAI calls.

On the live generator the model returned the EPLI line with the package's whole forms list:
68 forms, more than the General Liability section's own 59. The quote has one EPLI form,
EPL100 06 24 "EPLI Coverage Form". Stefan: "for EPLI we just need those forms w Southlake".

  * an EPLI line that is part of a Southlake GL quote keeps only its employment practices forms,
    whether the model returned the line or the split made it
  * CG 21 47 "Employment Related Practices Exclusion" is a general liability form, not one of them
  * the forms come from the EPLI line's own list, else the GL list, else the Schedule of Forms;
    when none is found the list is left alone
  * the GL forms list, the premiums and Berkley quotes do not change
"""
import copy
import os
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

import premium_reconcile as pr  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── the quote's text ─────────────────────────────────────────────────────────────────────────
TEXT = """--- Page 1 ---
FUTURISTIC UNDERWRITERS                                                QUOTATION
                                              SOUTHLAKE SPECIALTY INSURANCE COMPANY
INSURED INFORMATION: DOWNTOWN OCALA LLC
COVERAGE – GENERAL LIABILITY
GENERAL LIABILITY LIMITS                                                  OPTIONAL COVERAGES/LIMITS
  Each Occurrence                             $ 1,000,000               Coverage                          Limit          Retention Premium
  General Aggregate                           $ 2,000,000               Employment Practices Liability $ 1,000,000 $ 5,000              $ 3,874

PREMIUM BREAKDOWN:
                              Total General Liability Premium:          $ 67,078.00                                      15.0

                                           Total Package Premium: $ 67,078.00
                                                            Broker Fee: $ 1,250.00
                                                   Surplus Lines Tax: $ 3,313.65
                                                      Stamping Fee: $ 20.12
                                              Total Package Cost: $ 71,661.77

--- Page 16 ---
PREMIUM BREAKDOWN

GENERAL LIABILITY                                      PREMIUM
 GL Premium                                            $61,242.73
 Additional Insured Premium                              $800.00
 Breach Response (Optional Coverage)                      $98.00
 EPLI (Optional Coverage)                               $3,874.00
 Enviro Pack (Optional Coverage)                         $100.00
 Workplace Violence (Optional Coverage)                  $153.00
 GL (CPC) Hired and Non-Owned Auto Liability             $750.00
 InnKeepers Liability                                     $60.00
TOTAL PREMIUM                                          $67,078.00
 Stamping Fee                                             $20.12
 Surplus Lines Tax                                      $3,313.65
TOTAL WITH FEE AND TAX                                 $70,411.77
                                                  FUT 1021 04/24

--- Page 18 ---
SCHEDULE OF FORMS

FORM NAME      EDITION   FORM DESCRIPTION                                      COVERAGE LINE

IL DS 00       09/08     Common Policy Declarations                            Interline
CG DS 01       10/10     General Liability Declarations                        General Liability
FUT 1006       04/24     Schedule of Forms                                     Interline
CG 00 01       04/13     Commercial General Liability Coverage Form            General Liability
EPL100 06 24   06/24     EPLI Coverage Form                                    General Liability
CG 21 47       12/07     Employment Related Practices Exclusion                General Liability
GLF-107        04/24     Exclusion - Injury to employee and worker             General Liability
GLF-163        06/25     Innkeepers Liability                                  General Liability
IL 00 17       11/01     Common Policy Conditions                              Interline
                                           FUT 1006 04/24
"""
FNAME = "Downwtown Ocala Quote V2.pdf"
SL = "SOUTHLAKE SPECIALTY INSURANCE COMPANY"
GL_FORMS = [
    {"form_number": "IL DS 00 09/08", "description": "Common Policy Declarations"},
    {"form_number": "CG DS 01 10/10", "description": "General Liability Declarations"},
    {"form_number": "FUT 1006 04/24", "description": "Schedule of Forms"},
    {"form_number": "CG 00 01 04/13", "description": "Commercial General Liability Coverage Form"},
    {"form_number": "EPL100 06 24", "description": "EPLI Coverage Form"},
    {"form_number": "CG 21 47 12/07", "description": "Employment Related Practices Exclusion"},
    {"form_number": "GLF-107 04/24", "description": "Exclusion - Injury to employee and worker"},
    {"form_number": "GLF-163 06/25", "description": "Innkeepers Liability"},
    {"form_number": "IL 00 17 11/01", "description": "Common Policy Conditions"},
]
ONE = [{"form_number": "EPL100 06 24", "description": "EPLI Coverage Form"}]


def gl_cov(forms=None, carrier=SL):
    return {"carrier": carrier, "carrier_admitted": False, "am_best_rating": "A- VIII",
            "premium": 63204, "taxes_fees": 4583.77, "total_premium": 67787.77,
            "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}, {"description": "General Aggregate", "limit": "$2,000,000"}],
            "forms_endorsements": copy.deepcopy(GL_FORMS if forms is None else forms), "subjectivities": []}


def run(covs, text=TEXT):
    d = {"coverages": copy.deepcopy(covs), "warnings": []}
    pr.run_premium_pass(d, [{"filename": FNAME, "text": text}])
    return d


def forms_of(d, key):
    return [{"form_number": f.get("form_number"), "description": f.get("description")} for f in d["coverages"][key]["forms_endorsements"]]


# ── which forms are employment practices forms ───────────────────────────────────────────────
check(pr._is_epl_form({"form_number": "EPL100 06 24", "description": "EPLI Coverage Form"}), "an EPL form number")
check(pr._is_epl_form({"form_number": "FUT 77", "description": "Employment Practices Liability Endorsement"}), "a title that says employment practices liability")
check(not pr._is_epl_form({"form_number": "CG 21 47 12/07", "description": "Employment Related Practices Exclusion"}),
      "the CGL's employment practices exclusion is not an EPLI form")
check(not pr._is_epl_form({"form_number": "GLF-107 04/24", "description": "Exclusion - Injury to employee and worker"}), "an employee injury exclusion is not one")
check(not pr._is_epl_form({"form_number": "CG 00 01 04/13", "description": "Commercial General Liability Coverage Form"})
      and not pr._is_epl_form("EPL100") and not pr._is_epl_form({}), "other forms and bad rows are not")

# ── the live case: the model returned EPLI with the whole forms list ─────────────────────────
whole = copy.deepcopy(GL_FORMS) + [{"form_number": "CG 21 44 04/17", "description": "Limitation Of Coverage To Designated Premises"}]
d = run({"general_liability": gl_cov(), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874, "forms_endorsements": whole,
                                                 "limits": [{"description": "EPL Aggregate", "limit": "$1,000,000"}]}})
check(forms_of(d, "epli") == ONE, f"EPLI keeps its one employment practices form: {forms_of(d, 'epli')}")
check(forms_of(d, "general_liability") == GL_FORMS, "the General Liability forms list is not touched")
check(d["coverages"]["epli"]["limits"] == [{"description": "EPL Aggregate", "limit": "$1,000,000"}], "nothing else on the EPLI line changes")
c = d["coverages"]
check((c["epli"]["premium"], c["epli"]["total_premium"]) == (3874, 3874) and c["epli"].get("carved_from") == "general_liability"
      and round(c["general_liability"]["total_premium"] + c["epli"]["total_premium"], 2) == 71661.77,
      f"premiums as before: GL {c['general_liability']['total_premium']} + EPLI {c['epli']['total_premium']}")
check(not any("forms" in w.lower() for w in d["warnings"]), f"no review note about it: {d['warnings']}")

# the split makes the line when the model did not
d = run({"general_liability": gl_cov()})
check(forms_of(d, "epli") == ONE, f"a line the split makes gets the same one form, not the exclusion: {forms_of(d, 'epli')}")

# the model's EPLI list did not have the form: it comes from the GL list
d = run({"general_liability": gl_cov(), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874,
                                                 "forms_endorsements": [f for f in whole if not f["form_number"].startswith("EPL")]}})
check(forms_of(d, "epli") == ONE, f"taken from the General Liability list: {forms_of(d, 'epli')}")

# neither list has it: it comes from the quote's Schedule of Forms
no_epl = [f for f in GL_FORMS if not f["form_number"].startswith("EPL")]
d = run({"general_liability": gl_cov(no_epl), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874, "forms_endorsements": copy.deepcopy(no_epl)}})
got = forms_of(d, "epli")
check(len(got) == 1 and got[0]["form_number"].startswith("EPL100") and got[0]["description"] == "EPLI Coverage Form",
      f"taken from the Schedule of Forms: {got}")

# no employment practices form anywhere: the list is left as it is
NO_SCHED = TEXT.split("--- Page 18 ---")[0]
d = run({"general_liability": gl_cov(no_epl), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874, "forms_endorsements": copy.deepcopy(no_epl)}}, NO_SCHED)
check(forms_of(d, "epli") == no_epl, "nothing to go by: the EPLI forms list is not emptied")

# an EPLI line that already holds only its forms is not rewritten
mine = [{"form_number": "EPL100 06 24", "description": "EPLI Coverage Form", "note": "kept"}]
d = run({"general_liability": gl_cov(), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874, "forms_endorsements": copy.deepcopy(mine)}})
check(d["coverages"]["epli"]["forms_endorsements"] == mine, "already right: left as it is")

# two spellings of one form are one form
dup = [{"form_number": "EPL100 06 24", "description": "EPLI Coverage Form"}, {"form_number": "EPL 100 06/24", "description": "EPLI Coverage Form"},
       {"form_number": "EPL101 06 24", "description": "Wage and Hour Defense Sublimit"}]
d = run({"general_liability": gl_cov(), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874, "forms_endorsements": dup + whole}})
check([f["form_number"] for f in forms_of(d, "epli")] == ["EPL100 06 24", "EPL101 06 24"], f"one row per form, every EPL form kept: {forms_of(d, 'epli')}")

# ── other carriers: unchanged ────────────────────────────────────────────────────────────────
BERKLEY = """--- Page 2 ---
BERKLEY HOSPITALITY                                   COMMERCIAL GENERAL LIABILITY QUOTE 6812287783
Berkley Assurance Company
Coverage Part                                                    Premium
Premises / Operations                                         $109,500.00
Hired and Non-Owned Auto Liability                              $1,583.00
Terrorism Risk Insurance Act                                      $125.00
Employment-Related Practices Liability                          $2,255.00
Total Advance Premium                                         $113,463.00

Total Premium                                                 $113,463.00
Total Surcharges, Taxes and Fees                                $6,636.32
Total including Premium, Surcharges, Taxes and Fees           $120,099.32
""" + ("Berkley general liability quotation terms and conditions. " * 5)
B = "Berkley Assurance Company"
b_forms = [{"form_number": "CG 00 01 04/13", "description": "Commercial General Liability Coverage Form"},
           {"form_number": "BR5027 01/20", "description": "Employment-Related Practices Liability Coverage"},
           {"form_number": "CG 21 47 12/07", "description": "Employment-Related Practices Exclusion"}]
d = run({"general_liability": dict(gl_cov(b_forms, B), premium=113338, total_premium=119974.32, taxes_fees=6636.32),
         "epli": {"carrier": B, "premium": 2255, "total_premium": 2255, "forms_endorsements": copy.deepcopy(b_forms)}}, BERKLEY)
check(forms_of(d, "epli") == b_forms, "Berkley: an EPLI line the model returned keeps the list it came with")
d = run({"general_liability": dict(gl_cov(b_forms, B), premium=113338, total_premium=119974.32, taxes_fees=6636.32)}, BERKLEY)
check([f["form_number"] for f in forms_of(d, "epli")] == ["BR5027 01/20", "CG 21 47 12/07"], f"Berkley: a line the split makes is as before: {forms_of(d, 'epli')}")
check(round(d["coverages"]["general_liability"]["total_premium"] + d["coverages"]["epli"]["total_premium"], 2) == 120099.32, "Berkley premiums as before")


# ── the proposal ─────────────────────────────────────────────────────────────────────────────
d = run({"general_liability": gl_cov(), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874, "forms_endorsements": whole,
                                                 "limits": [{"description": "EPL Aggregate", "limit": "$1,000,000"}], "subjectivities": []}})
data = {"client_name": "Downtown Ocala LLC", "client_info": {"named_insured": "Downtown Ocala LLC"}, "named_insureds": ["Downtown Ocala LLC"],
        "locations": [{"number": "1", "name": "Hilton Garden Inn", "address": "120 E Silver Springs Blvd", "city": "Ocala", "state": "FL", "tiv": 0}],
        "coverages": d["coverages"], "payment_options": [], "warnings": [], "expiring_premiums": {}, "expiring_details": {}}
with tempfile.TemporaryDirectory() as tmp:
    out = os.path.join(tmp, "p.docx")
    pg.generate_proposal(copy.deepcopy(data), out)
    doc = docx.Document(out)
tb = [[[cell.text.strip() for cell in r.cells] for r in t.rows] for t in doc.tables]
with_epl = [t for t in tb if any(r and r[0].startswith("EPL100") for r in t)]
check(len(with_epl) == 2, f"the EPLI form prints in the GL forms table and in the EPLI forms table: {len(with_epl)}")
sizes = sorted(len(t) - 1 for t in with_epl)
check(sizes == [1, len(GL_FORMS)], f"the EPLI section's table has the one form; GL's has all {len(GL_FORMS)}: {sizes}")

# ── wiring ───────────────────────────────────────────────────────────────────────────────────
src = open(os.path.join(ROOT, "premium_reconcile.py"), encoding="utf-8").read()
body = src[src.index("def split_embedded_epli("):src.index("# --------------------------------------------------------------------------- packages")]
check("_epl_forms_only(covs[epli_key], gl, ff)" in body and "_EPL_FORMS_ONLY_CARRIERS" in body, "the EPLI split trims the forms for the listed carriers")
check(pr._EPL_FORMS_ONLY_CARRIERS == ("southlake",), "Southlake only")

print(f"epli_forms_test: {PASS} checks passed")
