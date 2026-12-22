"""Liquor Liability as its own line on a Southlake package, and the Information Summary's sales
and liquor exposure (Downtown Ocala LLC, Dec 22 2026).

Run from the repo root:  python3 tests/liquor_split_test.py
Self-contained: text in the layout the quote prints, the GL coverage in the shape the live
extraction returned it. No OpenAI calls.

The Southlake package quote prints a general liability part and a liquor liability part, each
with its own premium and total. The model put the whole package on the General Liability line
on every run, and the proposal had no Liquor Liability line. The Information Summary printed
Total Sales / Exposure $8,150,000 and Liquor Liability Exposure $2,500,000.

  * liquor_split - reads the liquor limits line, the liquor class schedule and the forms listed
    under coverage line "Liquor Liability"; makes the Liquor Liability coverage and moves its
    limits, deductible, class and forms out of the GL coverage
  * premium_reconcile - GL $67,787.78 + Liquor $6,398.97 + EPLI $3,874.00 = Total Package Cost
    $78,060.75; a line made by a split is never matched as a host of its own
  * proposal_generator - Total Sales / Exposure $6,450,000 (the restaurant sales rated on two
    lines count once, liquor receipts are not added) and Liquor Liability Exposure $450,000
  * nothing changes for another carrier, an existing liquor line, an optional liquor part, a
    quote with no liquor part, or a package with a property part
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

import liquor_split as ls  # noqa: E402
import premium_reconcile as pr  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── the quote's text, in the layout it prints ────────────────────────────────────────────────
PAGE1 = """--- Page 1 ---
FUTURISTIC UNDERWRITERS                                                QUOTATION
                                              SOUTHLAKE SPECIALTY INSURANCE COMPANY
INSURED INFORMATION: DOWNTOWN OCALA LLC
                                  DBA: Hilton Garden Inn
LOCATIONS:                        See attached for Schedule of Locations

COVERAGE – GENERAL LIABILITY

Class Code – Classification                                                            Exposure                 Rate               Premium

45193   Hotels and Motels - without pools or beaches - four stories or more                  5,200,000              8.9868             $ 46,731
16916   Restaurants - with sales of alcoholic beverages that are 30% or more                 1,250,000             10.9883             $ 13,735
                     See attached for full list of classes

GENERAL LIABILITY LIMITS                                                  OPTIONAL COVERAGES/LIMITS
  Each Occurrence                             $ 1,000,000               Coverage                          Limit          Retention Premium
  General Aggregate                           $ 2,000,000               Employment Practices Liability $ 1,000,000 $ 5,000              $ 3,874
  Deductible                       $ 2,500 Per Occurrence
LIQUOR LIABILITY LIMITS
 Each Common Cause Limit $ 1,000,000                        Aggregate Limit $ 1,000,000          Deductible $ 2,500             Common Cause

PREMIUM BREAKDOWN:
                              Total General Liability Premium:          $ 67,078.00                                      15.0
                                Total Liquor Liability Premium: $ 6,096.00                                               15.0

                                           Total Package Premium: $ 73,174.00
                                                            Broker Fee: $ 1,250.00
                                                   Surplus Lines Tax: $ 3,614.80
                                                      Stamping Fee: $ 21.95
                                              Total Package Cost: $ 78,060.75
                                                   *Total Cost if TRIA is accepted: $ 78,712.02                                 *MEP :25 %
"""
DETAIL = """--- Page 16 ---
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

LIQUOR LIABILITY                                       PREMIUM
 Liquor Premium                                         $6,096.00
TOTAL PREMIUM                                           $6,096.00
 Stamping Fee                                               $1.83
 Surplus Lines Tax                                       $301.14
TOTAL WITH FEE AND TAX                                  $6,398.97

TOTAL PACKAGE PREMIUM                                  $73,174.00
 Stamping Fee                                             $21.95
 Surplus Lines Tax                                      $3,614.80
TOTAL PACKAGE COST                                     $76,810.75
                                                  FUT 1021 04/24
"""
FORMS = """--- Page 18 ---
SCHEDULE OF FORMS

FORM NAME      EDITION   FORM DESCRIPTION                                      COVERAGE LINE

IL DS 00       09/08     Common Policy Declarations                            Interline
CG DS 01       10/10     General Liability Declarations                        General Liability
CG DS 03       07/01     Liquor Liability Declarations                         Liquor Liability
FUT 1006       04/24     Schedule of Forms                                     Interline
FUT 2004       04/24     Schedule of Classes (Liquor Liability)                Interline
CG 00 01       04/13     Commercial General Liability Coverage Form            General Liability
GLF-105        04/24     Premium Audit Conditions Amended                      General Liability
CG 21 44       04/17     Limitation Of Coverage To Designated Premises,        General Liability
                         Project Or Operation
CG 00 33            04/13     Liquor Liability Coverage Form                            Liquor Liability
CG 34 45            12/19     Exclusion - Cross Suits Liability                         Liquor Liability
CG 03 05            01/01     Deductible Liability Insurance        (For Use With       Liquor Liability
                              Liquor Policies)
                                           FUT 1006 04/24

--- Page 20 ---
FORM NAME         EDITION   FORM DESCRIPTION                                      COVERAGE LINE

LL FLIQL-100      04/24     Amendment Supplementary Payments                      Liquor Liability
IL 00 17          11/01     Common Policy Conditions                              Interline
IL 09 53          01/15     Exclusion Of Certified Acts Of Terrorism              Interline
GLF 135           06/24     Hired And Non-Owned Auto Liabiilty Endorsement        General Liability
GLF-163           06/25     Innkeepers Liability                                  General Liability
                                        FUT 1006 04/24
"""
CLASSES = """--- Page 21 ---
Schedule of Classes (General Liability)
Location   Class Code and Description                                 Exposure Amount Rate     Premium
           45193 - Hotels and Motels - without pools or beaches - four
Primary                                                                5,200,000.00   8.987    $ 46,731
           stories or more
                                                    FUT 1004 04/24

--- Page 22 ---
Schedule of Classes (Liquor Liability)
Location   Class Code and Description                              Exposure Amount   Premium
Primary    58177 - Hotels/Motels                                   450,000           $ 6,096.00
                                                FUT 2001 01/25
"""
TEXT = PAGE1 + DETAIL + FORMS + CLASSES
FNAME = "Downwtown Ocala Quote V2.pdf"
SL = "SOUTHLAKE SPECIALTY INSURANCE COMPANY"
RESTAURANT = ("Restaurants - with sales of alcoholic beverages that are 30% or more but less than 75% of the total "
              "annual receipts of the restaurants - without dance floor")

# ── readers ──────────────────────────────────────────────────────────────────────────────────
limits, ded = ls.read_liquor_terms(TEXT)
check(limits == [{"description": "Each Common Cause Limit", "limit": "$1,000,000"},
                 {"description": "Aggregate Limit", "limit": "$1,000,000"}], limits)
check(ded == "$2,500 Common Cause", f"deductible with its basis, nothing from the next line: {ded!r}")
check(ls.read_liquor_terms("no liquor here") == ([], ""), "no liquor limits line")

check(ls.read_liquor_classes(TEXT) == [{"location": "Primary", "class_code": "58177", "classification": "Hotels/Motels",
                                        "exposure": "450,000", "premium": "6,096.00"}], ls.read_liquor_classes(TEXT))
check(ls.read_liquor_classes(TEXT + CLASSES.split("--- Page 22 ---")[1].join(["--- Page 60 ---", ""])) == ls.read_liquor_classes(TEXT),
      "the schedule printed again (specimen policy) is not counted twice")
check(ls.read_liquor_classes(PAGE1) == [], "the GL class table on page 1 is not the liquor schedule")

forms = ls.read_liquor_forms(TEXT)
check([f["name"] for f in forms] == ["CG DS 03", "CG 00 33", "CG 34 45", "CG 03 05", "LL FLIQL-100"], [f["name"] for f in forms])
check(forms[3]["description"] == "Deductible Liability Insurance (For Use With Liquor Policies)",
      f"a title that wraps is joined, without the Line column in it: {forms[3]['description']!r}")
check(forms[0]["edition"] == "07/01" and forms[4]["description"] == "Amendment Supplementary Payments", forms)
check(not any("Designated Premises" in f["description"] or "Project Or Operation" in f["description"] for f in forms),
      "a General Liability row's wrapped title is not picked up")

ff = pr._FileFigures(FNAME, TEXT)
part = ls.liquor_part(ff)
check(part is not None and part[0]["value"] == 6096.0 and part[1] == 6398.97, f"the liquor part and its own total: {part}")
check(ls._is_same_form("CG 00 33 04/13", forms[1]) and ls._is_same_form("CG 00 33", forms[1]) and ls._is_same_form("CG0033 0413", forms[1]),
      "one form, three spellings")
check(not ls._is_same_form("CG 00 33 12/07", forms[1]) and not ls._is_same_form("CG 00 01 04/13", forms[1]), "another edition or form is not it")


# ── the GL coverage as the live extraction returned it (Dec 22 2026) ─────────────────────────
def gl_cov(premium=69300, total=74186.75, carrier=SL):
    return {
        "carrier": carrier, "carrier_admitted": False, "am_best_rating": "A- VIII",
        "premium": premium, "taxes_fees": round(total - premium, 2), "total_premium": total,
        "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"},
                   {"description": "Damage to Premises Rented", "limit": "$100,000"},
                   {"description": "Medical Expense", "limit": "$5,000"},
                   {"description": "Personal & Advertising Injury", "limit": "$1,000,000"},
                   {"description": "General Aggregate", "limit": "$2,000,000"},
                   {"description": "Products/Completed Ops Aggregate", "limit": "$2,000,000"},
                   {"description": "Liquor Liability - Each Common Cause Limit", "limit": "$1,000,000"},
                   {"description": "Liquor Liability - Aggregate Limit", "limit": "$1,000,000"}],
        "gl_deductible": "$2,500 Per Occurrence",
        "deductibles": [{"description": "General Liability - Bodily Injury & Property Damage (BIPD)", "amount": "$2,500 Per Occurrence"},
                        {"description": "Liquor Liability", "amount": "$2,500 Common Cause"},
                        {"description": "Workplace Violence", "amount": "$5,000 Per Claim/ Incident/ Loss"}],
        "schedule_of_classes": [
            {"location": "Primary", "class_code": "45193", "classification": "Hotels and Motels - without pools or beaches - four stories or more",
             "exposure": "5,200,000", "rate": "8.987", "premium": "46,731"},
            {"location": "Primary", "class_code": "16916", "classification": RESTAURANT, "exposure": "1,250,000", "rate": "10.988", "premium": "13,735"},
            {"location": "Primary", "class_code": "16916", "classification": RESTAURANT, "exposure": "1,250,000", "rate": "0.621", "premium": "776"},
            {"location": "Primary", "class_code": "58177", "classification": "Hotels/Motels", "exposure": "450,000", "rate": "13.5466", "premium": "6,096.00"}],
        "additional_coverages": [{"description": "Workplace Violence", "limit": "$50,000", "deductible": "$5,000"}],
        "forms_endorsements": [
            {"form_number": "IL DS 00 09/08", "description": "Common Policy Declarations"},
            {"form_number": "CG DS 01 10/10", "description": "General Liability Declarations"},
            {"form_number": "CG DS 03 07/01", "description": "Liquor Liability Declarations"},
            {"form_number": "FUT 1006 04/24", "description": "Schedule of Forms"},
            {"form_number": "FUT 2004 04/24", "description": "Schedule of Classes (Liquor Liability)"},
            {"form_number": "CG 00 01 04/13", "description": "Commercial General Liability Coverage Form"},
            {"form_number": "GLF-105 04/24", "description": "Premium Audit Conditions Amended"},
            {"form_number": "CG 21 44 04/17", "description": "Limitation Of Coverage To Designated Premises, Project Or Operation"},
            {"form_number": "CG 00 33 04/13", "description": "Liquor Liability Coverage Form"},
            {"form_number": "CG 34 45 12/19", "description": "Exclusion - Cross Suits Liability"},
            # as the forms audit appends it: the Line column caught in the wrapped title
            {"form_number": "CG 03 05 01/01", "description": "Deductible Liability Insurance (For Use With Liquor Liability Liquor Policies)",
             "schedule_verified": True},
            {"form_number": "IL 00 17 11/01", "description": "Common Policy Conditions"},
            {"form_number": "IL 09 53 01/15", "description": "Exclusion Of Certified Acts Of Terrorism"},
            {"form_number": "GLF 135 06/24", "description": "Hired And Non-Owned Auto Liabiilty Endorsement"},
            {"form_number": "GLF-163 06/25", "description": "Innkeepers Liability"}],
        "subjectivities": ["Signed TRIA form"], "policy_period": "01/01/2027 - 01/01/2028",
    }


STALE = (f"Coverage check — '{FNAME}': liquor liability is carried inside the extracted general liability coverage "
         "(sublimit, extension or endorsement), not as a separate line. Nothing was re-extracted; confirm it is shown where you want it.")


def run(covs, text=TEXT, warnings=None):
    d = {"coverages": copy.deepcopy(covs), "warnings": list(warnings or [])}
    pr.run_premium_pass(d, [{"filename": FNAME, "text": text}])
    return d


def fig(d, key):
    c = d["coverages"][key]
    return (c.get("premium"), c.get("taxes_fees"), c.get("total_premium"))


d = run({"general_liability": gl_cov()}, warnings=[STALE, "Some other note"])
c = d["coverages"]
lq, g = c.get("liquor_liability") or {}, c["general_liability"]
check(set(c) == {"general_liability", "liquor_liability", "epli"}, f"three lines from the one quote: {sorted(c)}")
check(fig(d, "liquor_liability") == (6096.0, 302.97, 6398.97), f"liquor: its premium and its own total with fee and tax: {fig(d, 'liquor_liability')}")
check(fig(d, "general_liability") == (63204.0, 4583.78, 67787.78), f"GL keeps the broker fee: {fig(d, 'general_liability')}")
check(fig(d, "epli") == (3874.0, 0, 3874.0), f"EPLI as before: {fig(d, 'epli')}")
check(round(sum(c[k]["total_premium"] for k in c), 2) == 78060.75, "the three lines add up to Total Package Cost")
check(lq["carrier"] == SL and lq["carrier_admitted"] is False and lq["am_best_rating"] == "A- VIII"
      and lq["policy_period"] == "01/01/2027 - 01/01/2028", "carrier details come from the package")
check(lq.get("carved_from") == "general_liability" and lq.get("embedded_in") == "general_liability" and lq.get("_source_file") == FNAME,
      "marked as a part of the GL quote, so removing it on the review screen gives the premium back")
check("premium_check" not in lq, "a line made by the split is not matched as a host of its own")

check(lq["limits"] == [{"description": "Each Common Cause Limit", "limit": "$1,000,000"},
                       {"description": "Aggregate Limit", "limit": "$1,000,000"}], f"liquor limits, prefix dropped: {lq['limits']}")
check([r["description"] for r in g["limits"]] == ["Each Occurrence", "Damage to Premises Rented", "Medical Expense",
                                                   "Personal & Advertising Injury", "General Aggregate", "Products/Completed Ops Aggregate"],
      f"GL limits are the six GL limits: {[r['description'] for r in g['limits']]}")
check(lq["deductibles"] == [{"description": "Liquor Liability", "amount": "$2,500 Common Cause"}], lq["deductibles"])
check([r["description"] for r in g["deductibles"]] == ["General Liability - Bodily Injury & Property Damage (BIPD)", "Workplace Violence"],
      "the liquor deductible left the GL table")
check([r["class_code"] for r in lq["schedule_of_classes"]] == ["58177"] and lq["schedule_of_classes"][0]["rate"] == "13.5466",
      f"the liquor class moved with what the extraction had on it: {lq['schedule_of_classes']}")
check([r["class_code"] for r in g["schedule_of_classes"]] == ["45193", "16916", "16916"], "GL keeps its own classes")
check(g["additional_coverages"] == [{"description": "Workplace Violence", "limit": "$50,000", "deductible": "$5,000"}], "other extensions untouched")

lforms = [f["form_number"] for f in lq["forms_endorsements"]]
check(lforms[:5] == ["CG DS 03 07/01", "CG 00 33 04/13", "CG 34 45 12/19", "CG 03 05 01/01", "LL FLIQL-100 04/24"],
      f"the five Liquor Liability forms first, in the schedule's order: {lforms}")
check(lforms[5:] == ["IL DS 00 09/08", "FUT 1006 04/24", "FUT 2004 04/24", "IL 00 17 11/01", "IL 09 53 01/15"],
      f"then the policy-wide (Interline) forms: {lforms[5:]}")
check(lq["forms_endorsements"][3]["description"] == "Deductible Liability Insurance (For Use With Liquor Policies)",
      f"the audit's wrapped title is cleaned: {lq['forms_endorsements'][3]['description']!r}")
check(lq["forms_endorsements"][4] == {"form_number": "LL FLIQL-100 04/24", "description": "Amendment Supplementary Payments"},
      "a liquor form the extraction did not have is taken from the schedule")
gforms = [f["form_number"] for f in g["forms_endorsements"]]
check(gforms == ["IL DS 00 09/08", "CG DS 01 10/10", "FUT 1006 04/24", "FUT 2004 04/24", "CG 00 01 04/13", "GLF-105 04/24", "CG 21 44 04/17",
                 "IL 00 17 11/01", "IL 09 53 01/15", "GLF 135 06/24", "GLF-163 06/25"], f"GL keeps its own and the Interline forms: {gforms}")
check(d["warnings"][0] == "Some other note" and not any("carried inside" in w for w in d["warnings"]), "the stale 'carried inside' note is gone")
note = [w for w in d["warnings"] if w.startswith("Premium check")]
check(len(note) == 1 and "Liquor Liability $6,398.97" in note[0] and "EPLI $3,874.00" in note[0]
      and "General Liability carries $67,787.78" in note[0] and "$78,060.75, the printed total" in note[0], note)
check(not any(w.startswith("REVIEW REQUIRED") for w in d["warnings"]), f"no review flag: {d['warnings']}")

# whatever the model put on the GL line, the three lines come out the same
for name, (p, t) in {"EPLI tax taken off": (69300, 73994.21), "GL part only": (67078, 70411.77), "liquor left out": (63204, 66537.77)}.items():
    dd = run({"general_liability": gl_cov(p, t)})
    check(fig(dd, "general_liability") == (63204.0, 4583.78, 67787.78) and fig(dd, "liquor_liability") == (6096.0, 302.97, 6398.97),
          f"{name}: {fig(dd, 'general_liability')} / {fig(dd, 'liquor_liability')}")

# what the extraction did not carry is read from the quote
bare = gl_cov()
bare["limits"] = bare["limits"][:6]
bare["deductibles"] = bare["deductibles"][:1]
bare["schedule_of_classes"] = bare["schedule_of_classes"][:3]
bare["forms_endorsements"] = [f for f in bare["forms_endorsements"] if not f["form_number"].startswith(("CG DS 03", "CG 00 33", "CG 34 45", "CG 03 05"))]
dd = run({"general_liability": bare})
lq2 = dd["coverages"]["liquor_liability"]
check(lq2["limits"] == limits and lq2["deductibles"] == [{"description": "Liquor Liability", "amount": "$2,500 Common Cause"}],
      f"limits and deductible from the LIQUOR LIABILITY LIMITS line: {lq2['limits']} {lq2['deductibles']}")
check(lq2["schedule_of_classes"] == ls.read_liquor_classes(TEXT), "the class from the liquor schedule page")
check([f["form_number"] for f in lq2["forms_endorsements"]][:5] == lforms[:5], "the five forms from the Schedule of Forms")
check(len(dd["coverages"]["general_liability"]["limits"]) == 6 and len(dd["coverages"]["general_liability"]["deductibles"]) == 1, "GL untouched where it had nothing of liquor")

# ── when nothing is split ────────────────────────────────────────────────────────────────────
ACME_TEXT = TEXT.replace("SOUTHLAKE SPECIALTY INSURANCE COMPANY", "ACME SPECIALTY INSURANCE COMPANY")
dd = run({"general_liability": gl_cov(73174, 78060.75, "Acme Specialty Insurance Company")}, ACME_TEXT)
check("liquor_liability" not in dd["coverages"] and len(dd["coverages"]["general_liability"]["limits"]) == 8,
      "another carrier's package: no line is made and GL keeps its rows")

mine = {"carrier": SL, "premium": 6096, "total_premium": 6096, "limits": [{"description": "My own row", "limit": "$1"}]}
dd = run({"general_liability": gl_cov(), "liquor_liability": mine})
check(dd["coverages"]["liquor_liability"]["limits"] == [{"description": "My own row", "limit": "$1"}]
      and len(dd["coverages"]["general_liability"]["limits"]) == 8, "a liquor line that already exists is left as it is")
check(fig(dd, "liquor_liability") == (6096.0, 302.97, 6398.97) and fig(dd, "general_liability") == (63204.0, 4583.78, 67787.78),
      "and the premium check still places it")

OPTIONAL = TEXT.replace("Total Liquor Liability Premium: $ 6,096.00", "Total Liquor Liability Premium (optional, if elected): $ 6,096.00")
dd = run({"general_liability": gl_cov()}, OPTIONAL)
check("liquor_liability" not in dd["coverages"], "a liquor part printed as optional is not made a line")

NO_LIQUOR = (PAGE1.replace("                                Total Liquor Liability Premium: $ 6,096.00                                               15.0\n", "")
             .replace("$ 73,174.00", "$ 67,078.00").replace("$ 3,614.80", "$ 3,313.65").replace("$ 21.95", "$ 20.12")
             .replace("$ 78,060.75", "$ 71,661.77") + DETAIL.split("LIQUOR LIABILITY")[0])
dd = run({"general_liability": gl_cov(63204, 67787.77)}, NO_LIQUOR)
check("liquor_liability" not in dd["coverages"] and fig(dd, "general_liability") == (63204.0, 4583.77, 67787.77),
      f"a quote with no liquor part: {sorted(dd['coverages'])} {fig(dd, 'general_liability')}")

WITH_PROPERTY = TEXT.replace("                                           Total Package Premium: $ 73,174.00",
                             "                                       Total Property Premium: $ 4,000.00\n\n"
                             "                                           Total Package Premium: $ 77,174.00")
check(ls.liquor_part(pr._FileFigures(FNAME, WITH_PROPERTY)) is None, "a package with a property part is not split here")
check(ls.split_embedded_liquor({}, []) == [] and ls.split_embedded_liquor({"coverages": {}}, None) == [], "empty data")


# ── Information Summary: total sales and liquor exposure ─────────────────────────────────────
rows4 = gl_cov()["schedule_of_classes"]
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": SL, "schedule_of_classes": rows4}}) == (6450000.0, 450000.0),
      f"liquor class still on the GL line: {pg._sales_and_liquor_exposure({'general_liability': {'carrier': SL, 'schedule_of_classes': rows4}})}")
check(pg._sales_and_liquor_exposure(c) == (6450000.0, 450000.0), f"after the split: {pg._sales_and_liquor_exposure(c)}")
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": "X", "schedule_of_classes": rows4[:3]}}) == (6450000.0, 1250000.0),
      "no liquor class on the quote: restaurant sales stand in, counted once")
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": "X", "total_sales": "$6,450,000", "schedule_of_classes": rows4}})
      == (6450000.0, 450000.0), "the carrier's own total sales still wins")
two = [dict(rows4[0], location="Location 1", exposure="2,000,000"), dict(rows4[0], location="Location 2", exposure="2,000,000")]
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": "X", "schedule_of_classes": two}})[0] == 4000000.0,
      "two hotels with the same class and sales are two hotels")
blank = [dict(rows4[0], location="", exposure="2,000,000"), dict(rows4[0], location="", exposure="2,000,000")]
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": "X", "schedule_of_classes": blank}})[0] == 4000000.0,
      "with no location on the rows, the same rate twice is two places, not a second rating line")
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": "X", "schedule_of_classes": [dict(rows4[1], location=""), dict(rows4[2], location="")]}})[0]
      == 1250000.0, "with no location, the same sales at a different rate is the second rating line")
check(pg._sales_and_liquor_exposure({"general_liability": {"carrier": "A", "schedule_of_classes": rows4[:3]},
                                     "general_liability_alt_1": {"carrier": "B", "schedule_of_classes": two},
                                     "liquor_liability_alt_1": {"carrier": "M", "schedule_of_classes": [rows4[3]]}}) == (10450000.0, 450000.0),
      "two GL policies add up; a second liquor quote counts")
check(pg._sales_and_liquor_exposure({}) == (0, 0) and pg._sales_and_liquor_exposure(None) == (0, 0), "empty data")
check(pg._is_liquor_class({"class_code": "58161"}) and pg._is_liquor_class({"class_code": "58173"})
      and pg._is_liquor_class({"classification": "Liquor Liability - Hotels"}) and not pg._is_liquor_class({"class_code": "16916", "classification": RESTAURANT}),
      "liquor classes by code or wording; a restaurant class is not one")


# ── the proposal ─────────────────────────────────────────────────────────────────────────────
def build(covs):
    data = {"client_name": "Downtown Ocala LLC", "client_info": {"named_insured": "Downtown Ocala LLC"},
            "named_insureds": ["Downtown Ocala LLC"],
            "locations": [{"number": "1", "name": "Hilton Garden Inn", "address": "120 E Silver Springs Blvd", "city": "Ocala", "state": "FL", "tiv": 0}],
            "coverages": copy.deepcopy(covs), "payment_options": [], "warnings": [], "expiring_premiums": {}, "expiring_details": {}}
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "p.docx")
        pg.generate_proposal(data, out)
        return docx.Document(out)


def tables(doc):
    return [[[cell.text.strip() for cell in r.cells] for r in t.rows] for t in doc.tables]


tb = tables(build(c))
prem = next(t for t in tb if t[0][0] == "Coverage" and "Proposed Premium" in t[0])
got = {r[0]: r[-1] for r in prem[1:]}
check(got.get("General Liability") == "$67,787.78" and got.get("Liquor Liability") == "$6,398.97" and got.get("EPLI") == "$3,874.00"
      and got.get("Total") == "$78,060.75", f"Premium Summary: {got}")
check(all("Southlake" in r[1] for r in prem[1:4]), f"all three under the Southlake name: {[r[1] for r in prem[1:4]]}")
info = {r[0]: r[1] for t in tb if t[0] == ["Item", "Details"] for r in t[1:]}
check(info.get("Total Sales / Exposure") == "$6,450,000", f"Information Summary total sales: {info.get('Total Sales / Exposure')}")
check(info.get("Liquor Liability Exposure") == "$450,000", f"Information Summary liquor exposure: {info.get('Liquor Liability Exposure')}")
limit_tables = [t for t in tb if t[0][:2] == ["Description", "Limit"]]
liquor_limits = [t for t in limit_tables if any(r[0] == "Each Common Cause Limit" for r in t)]
check(len(liquor_limits) == 1 and [r[0] for r in liquor_limits[0][1:]] == ["Each Common Cause Limit", "Aggregate Limit"],
      f"the Liquor section prints its own limits table: {[[r[0] for r in t] for t in liquor_limits]}")
check(not any(any("Common Cause" in r[0] for r in t) and any(r[0] == "Each Occurrence" for r in t) for t in limit_tables),
      "and the GL limits table has no liquor rows")
ded_tables = [t for t in tb if t[0][:2] == ["Peril", "Deductible"]]
check(any(t[1:] == [["Liquor Liability", "$2,500 Common Cause"]] for t in ded_tables), f"Liquor deductible table: {ded_tables}")
check(any(any("58177" in cell for cell in r) and any("450,000" in cell for cell in r) for t in tb for r in t),
      "the Liquor section prints its rating class and exposure")
form_tables = [t for t in tb if any(r and r[0].startswith("CG 00 33") for r in t)]
check(len(form_tables) == 1 and any(r[0].startswith("LL FLIQL-100") for r in form_tables[0])
      and not any(r[0].startswith("CG 00 01") for r in form_tables[0]), "the liquor forms print once, in the Liquor section")

# the same account before the split (another carrier's shape): the summary is right there too
tb0 = tables(build({"general_liability": gl_cov(73174, 78060.75, "Acme Specialty Insurance Company")}))
info0 = {r[0]: r[1] for t in tb0 if t[0] == ["Item", "Details"] for r in t[1:]}
check(info0.get("Total Sales / Exposure") == "$6,450,000" and info0.get("Liquor Liability Exposure") == "$450,000",
      f"liquor class on the GL line: {info0.get('Total Sales / Exposure')} / {info0.get('Liquor Liability Exposure')}")

# ── wiring ───────────────────────────────────────────────────────────────────────────────────
src = open(os.path.join(ROOT, "premium_reconcile.py"), encoding="utf-8").read()
body = src[src.index("def run_premium_pass("):]
check(body.index("split_embedded_epli(data, items)") < body.index("split_embedded_liquor(data, items)")
      < body.index("return run_premium_reconciliation(data, items)"), "EPLI split, then liquor split, then the premium check")
gen = open(os.path.join(ROOT, "proposal_generator.py"), encoding="utf-8").read()
check("total_sales, liquor_exposure = _sales_and_liquor_exposure(coverages)" in gen, "the Information Summary uses the one rule")

print(f"liquor_split_test: {PASS} checks passed")
