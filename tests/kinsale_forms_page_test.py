"""Regression checks for a forms list that runs onto a page with no heading (Kinsale).

Run from the repo root:  python3 tests/kinsale_forms_page_test.py
Self-contained: synthetic text in the layout pdftotext -layout produces, no OpenAI calls.

Why (Nov 30 2026, RR Bensalem LLC / Red Roof Trevose): the Kinsale GL quote lists 53 forms under
"Exclusions and Endorsements:" across pages 4 and 5 of its quote letter, one per line as
"CAS3173-1220 - Exclusion - Human Trafficking". The proposal listed the 34 on page 4 and left
off the 19 on page 5, the Human Trafficking exclusion among them:
  * page 5 has no heading and its hyphenated numbers matched no pattern in _score_page, so in a
    112-page file it fell outside the text the model saw;
  * the forms audit did not know the heading or the "NUMBER - Title" row, so it parsed no
    schedule and added nothing back.

  * forms_schedule_audit - "Exclusions and Endorsements:" header, "NUMBER - Title" rows, titles
    wrapped at the right margin, the list carried across a page break and footer
  * forms_schedule_audit.count_schedule_rows + proposal_extractor._score_page - a page of
    schedule rows is critical whatever its heading
"""
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if "openai" not in sys.modules:
    try:
        import openai  # noqa: F401
    except Exception:
        _m = types.ModuleType("openai")
        _m.OpenAI = object
        sys.modules["openai"] = _m

import forms_schedule_audit as fa  # noqa: E402
import proposal_extractor as pe  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        print(f"FAIL: {msg}")
        sys.exit(1)
    PASS += 1


PAGE_4 = """ Comments:


  Exclusions and Endorsements:
CAS1000-0521 - Commercial General Liability Declarations
ADF9013-1125 - Notice - Where to Report a Claim
ADF4001-0110 - Schedule of Forms
CG0001-0413 - Commercial General Liability Coverage Form
CAS2042-0418 - Limitation of Coverage A and Coverage C to Designated Location(s) or Project(s) or Event(s)
CG2034-1219 - Additional Insured - Lessor of Leased Equipment - Automatic Status When Required in Lease Agreement
with You
ADF3011-0115 - Exclusion of Other Acts of Terrorism Committed Outside the United States; Exclusion of Punitive
Damages Related to a Certified Act of Terrorism; Cap on Losses from Certified Acts of Terrorism
CAS3019-0320 - Exclusion - Liquor Liability
CAS3112-0923 - Limitation for Restaurants, Bars, Taverns

                                                                                                  Page 4 of 5"""
PAGE_5 = """CAS3124-0616 - Exclusion - Violation of Statutes That Govern E-Mails, Fax, Phone Calls or Other Methods of Sending
Material or Information
CAS3140-0626 - Exclusion - Pathogen and Related Hazards
CAS3173-1220 - Exclusion - Human Trafficking
CAS3199-0526 - Absolute Exclusion - Perfluoroalkyl And Polyfluoroalkyl Substances (PFAS)
CAS5018-0420 - Additional Insured- State or Governmental Agency or Subdivision or Political Subdivision Permits -
Blanket
IL0021-0908 - Nuclear Energy Liability Exclusion Endorsement (Broad Form)
ADF9004-0110 - Signature Endorsement
CAS3241-0324 - Exclusion - Opioids and Narcotics
This quote is subject to the specified conditions and may be withdrawn at any time prior to acceptance and in no event will it remain open beyond the
quote expiration date unless extended by us in writing.
Kinsale Insurance Company
P. O. Box 17008
Richmond, VA 23226
(804) 289-1300
                                                                                                  Page 5 of 5"""
NOTICE = """                    NOTICE OF TERRORISM INSURANCE COVERAGE
You are hereby notified that under the federal Terrorism Risk Insurance Act, as amended, the Company must make
available insurance coverage for losses arising out of acts of terrorism, as defined in Section 102(1) of the Act.
ADF9010 0321                                                                              Page 1 of 1"""
WANT = ["CAS1000-0521", "ADF9013-1125", "ADF4001-0110", "CG0001-0413", "CAS2042-0418", "CG2034-1219",
        "ADF3011-0115", "CAS3019-0320", "CAS3112-0923", "CAS3124-0616", "CAS3140-0626", "CAS3173-1220",
        "CAS3199-0526", "CAS5018-0420", "IL0021-0908", "ADF9004-0110", "CAS3241-0324"]

# --- the schedule parses whole, across the page break, in order -------------------------------
for joiner in ("\n--- Page 5 ---\n", "\f"):
    rows = fa.parse_forms_schedule("--- Page 4 ---\n" + PAGE_4 + joiner + PAGE_5 + "\n--- Page 6 ---\n" + NOTICE)
    got = [r["form_number"] for r in rows]
    check(got == WANT, f"schedule rows ({joiner!r}): {got}")
    d = {r["form_number"]: r["description"] for r in rows}
    check(d["CAS3173-1220"] == "Exclusion - Human Trafficking", d["CAS3173-1220"])
    check(d["CG2034-1219"].endswith("When Required in Lease Agreement with You"), d["CG2034-1219"])
    check(d["ADF3011-0115"].endswith("Cap on Losses from Certified Acts of Terrorism"), d["ADF3011-0115"])
    check(d["CAS3124-0616"].endswith("Other Methods of Sending Material or Information"), d["CAS3124-0616"])
    check(d["CAS5018-0420"].endswith("Political Subdivision Permits - Blanket"), d["CAS5018-0420"])
    check(d["CAS3241-0324"] == "Exclusion - Opioids and Narcotics", "the last row does not swallow the closing notice")
    check(d["ADF9013-1125"] == "Notice - Where to Report a Claim", d["ADF9013-1125"])

# page 5 alone (page 4 not in the text): still a schedule
alone = [r["form_number"] for r in fa.parse_forms_schedule("--- Page 5 ---\n" + PAGE_5)]
check(alone == WANT[9:], f"continuation page alone: {alone}")

# --- row splitting ---------------------------------------------------------------------------
check(fa._split_row("CAS3173-1220 - Exclusion - Human Trafficking") == ("Exclusion - Human Trafficking", "CAS3173-1220"),
      "number - title")
check(fa._split_row("CG 21 44 04 17 - Limitation of Coverage to Designated Premises")
      == ("Limitation of Coverage to Designated Premises", "CG 21 44 04 17"), "spaced ISO number - title")
check(fa._split_row("Exclusion - Assault or Battery          CG 21 01 04 13") == ("Exclusion - Assault or Battery", "CG 21 01 04 13"),
      "title-first layout unchanged")
check(fa._split_row("Limits - Each Occurrence $1,000,000") is None, "a limits line is not a row")
check(fa._split_row("Hotels and Motels - without pools or beaches") is None, "a class description is not a row")
check(fa._split_row("12/01/2026 - 12/01/2027 Policy Term") is None, "a policy period is not a row")
check(not fa._dash_row_continuation("CAS3241-0324 - Exclusion - Opioids and Narcotics",
                                    "This quote is subject to the specified conditions"), "a short row never wraps")

# --- the audit adds the page 5 rows back -----------------------------------------------------
text = "--- Page 1 ---\nKinsale Insurance Company\nCommercial General Liability\nPremium $48,540\n--- Page 4 ---\n" \
       + PAGE_4 + "\n--- Page 5 ---\n" + PAGE_5
cov = {"carrier": "Kinsale Insurance Company", "premium": 48540,
       "forms_endorsements": [{"form_number": n, "description": "x"} for n in WANT[:9]]}
data = {"coverages": {"general_liability": cov}}
warns = fa.run_forms_schedule_audit(data, [{"filename": "Kinsale GL Quote.pdf", "text": text}],
                                    pe._forms_audit_reject_factory)
audit = cov["forms_audit"]
check(audit["schedule_rows"] == 17 and audit["extracted_before"] == 9, audit)
check([a["form_number"] for a in audit["added"]] == WANT[9:], audit["added"])
check(audit["vetoed"] == [], f"nothing vetoed (CAS is not a Business Auto prefix): {audit['vetoed']}")
check([f["form_number"] for f in cov["forms_endorsements"]] == WANT, "quote order kept")
check(any("ADDED 8 missing rows" in w and "Human Trafficking" in w for w in warns), warns)

# an excess section never takes the GL quote's rows by a prefix guess, and vice versa
xs = {"carrier": "Kinsale Insurance Company", "premium": 30000, "forms_endorsements": []}
xs_text = ("--- Page 1 ---\nKinsale Insurance Company\nCommercial Excess Liability\nPremium $30,000\n"
           "  Exclusions and Endorsements:\nCAX1000-0521 - Commercial Excess Liability Declarations\n"
           "CAX3162-1121 - Absolute Exclusion - Firearms\nCAX3178-0322 - Exclusion - Assault, Battery, Abuse, Or Molestation\n"
           "ADF9004-0110 - Signature Endorsement\n")
d2 = {"coverages": {"umbrella": xs}}
fa.run_forms_schedule_audit(d2, [{"filename": "Kinsale Excess Quote.pdf", "text": xs_text}], pe._forms_audit_reject_factory)
check([f["form_number"] for f in xs["forms_endorsements"]]
      == ["CAX1000-0521", "CAX3162-1121", "CAX3178-0322", "ADF9004-0110"], xs["forms_endorsements"])

# --- page scoring ----------------------------------------------------------------------------
check(fa.count_schedule_rows(PAGE_5) == 8, fa.count_schedule_rows(PAGE_5))
check(fa.count_schedule_rows(NOTICE) == 0, "a specimen form page has no schedule rows")
check(pe._score_page(PAGE_5) >= 50, f"continuation page is critical: {pe._score_page(PAGE_5)}")
check(pe._score_page(PAGE_4) >= 50, f"first page of the list is critical: {pe._score_page(PAGE_4)}")
check(pe._score_page(NOTICE) < 10, f"a notice page is not: {pe._score_page(NOTICE)}")
SOV = "\n".join(f"{i}   {7000 + i} 55th Street, Sacramento, CA, 9582{i % 10}" for i in range(10, 22))
check(fa.count_schedule_rows(SOV) == 0, "a schedule of locations has no forms rows")
check(pe._score_page("Premium summary\nGeneral Liability   $48,540\nPolicy Fee   $1,000\nTotal   $51,516.20") < 50,
      "a premium page is scored as before")

# --- generator: the same quote's highlights and rating basis ----------------------------------
import proposal_generator as pg  # noqa: E402

check(pg._is_high_risk_exclusion("Exclusion- Liquor Liability", "umbrella"), "liquor exclusion with a tight dash")
check(pg._is_high_risk_exclusion("Exclusion - Liquor Liability", "general_liability"), "liquor exclusion, spaced dash")
check(pg._is_high_risk_exclusion("Exclusion - Human Trafficking", "general_liability"), "human trafficking")
check(not pg._is_high_risk_exclusion("Pennsylvania Changes-Cancellation and Non-Renewal", "umbrella"), "a state form is not flagged")
check(not pg._is_high_risk_exclusion("Additional Insured- State or Governmental Agency", "general_liability"),
      "an additional insured form is not flagged")
import tempfile  # noqa: E402
import docx  # noqa: E402

_gen = {"client_info": {"named_insured": "Test Hotel LLC"}, "locations": [], "coverages": {
    "umbrella": {"carrier": "Kinsale Insurance Company", "premium": 29402, "total_premium": 31554.06,
                 "limits": [{"description": "Each Occurrence", "limit": "$5,000,000"}],
                 "rating_basis": [{"exposure": "$2,750,000", "rate": "10.4"}],
                 "forms_endorsements": [{"form_number": "CAX3037-0911", "description": "Exclusion- Liquor Liability"}]},
    "workers_comp": {"carrier": "Markel", "premium": 5000, "total_premium": 5000,
                     "rating_basis": [{"state": "PA", "class_code": "9052", "classification": "Hotel", "payroll": "$400,000",
                                       "rate": "2.10"}]}}}
with tempfile.TemporaryDirectory() as _td:
    _out = os.path.join(_td, "k.docx")
    pg.generate_proposal(_gen, _out)
    _doc = docx.Document(_out)
_heads = [[c.text for c in t.rows[0].cells] for t in _doc.tables if any(c.text == "Rate" for c in t.rows[0].cells)]
check(any("Exposure" in h and "Payroll" not in h for h in _heads), f"excess rating basis reads Exposure: {_heads}")
check(any("Payroll" in h for h in _heads), f"workers comp rating basis keeps Payroll: {_heads}")

print(f"kinsale_forms_page_test: {PASS} checks passed")
