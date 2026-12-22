"""StarStone umbrella standing rules and optional coverages without placeholders
(Cherry Hospitality LLC, Dec 22 2026).

Run from the repo root:  python3 tests/starstone_umbrella_test.py
Self-contained: text in the layout Great Point's UmbrellaPro quote prints. No OpenAI calls.

Stefan, on the Cherry Hospitality proposal:
  * "optional coverages shouldn't have place holders just quotes" - General Liability (Option 2)
    and Active Assailant were premium indications ticked Optional and each printed an empty
    section (Carrier blank, Admitted, AM Best N/A)
  * "For starstone on excess always remove this section" - the application's Loss History -
    General Liability entry fields (Loss Run Valuation Date, Premium, # of Claims, Total Paid,
    Total Reserved)
  * "add the min requirements when we quote umbrella w Starstone National" - the quote's Minimum
    Requirements for Underlying Limits of Insurance table
  * "and attached quote subjectivity" - the application questions with their answers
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
from docx.table import Table  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

import proposal_generator as pg  # noqa: E402
import starstone_umbrella as su  # noqa: E402
import subjectivity_rules as sr  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── the quote's text ───────────────────────────────────────────────────────────────────────
QUOTE = """--- Page 2 ---
QUOTATION                                            Quotation Control Number: 10300000A
Named Insured:                             Paramount Real Estate Group, Inc.
Limits of Insurance:                       $10,000,000 Per Occurrence
                                           $10,000,000 Other Aggregate
Insuring Companies:                        $10M Primary - StarStone Specialty Insurance company - Non Admitted
Insured:                                   Sample Hospitality, LLC
Member Coverage Period:                    From: 12/23/2026 To: 12/23/2027

--- Page 3 ---
Quotation Control Number: 10300000A
Minimum Requirements for Underlying Limits of Insurance (Where Applicable):

Coverage                                Minimum Retained Limit
General Liability                       $1,000,000 Per Occurrence*
                                        $2,000,000 General Aggregate*
                                        $1,000,000 Products/Completed Operations Aggregate*
                                        $1,000,000 Each Occurrence Personal & Advertising Injury Defense Costs Do Not Erode
                                        the Retained Limits listed above
Automobile Liability                    $1,000,000 CSL*
                                        $1,000,000 if Hired and Non-Owned*
                                        Defense Costs Do Not Erode the Retained Limits listed above
Employee Benefits                       $1,000,000 Each Claim*
                                        $1,000,000 Aggregate
                                        Defense Costs Do Not Erode the Retained Limits listed above
Employers Liability                     $500,000 Each Accident*
                                        $500,000 Disease Policy Limit*
                                        $500,000 Disease Each Employee
                                        Defense Costs Do Not Erode the Retained Limits listed above
Non-Profit Directors & Officers      Retained Limits
Liability – (Soley for Condo & Co-Op $1,000,000 Wrongful Act
Exposures; Where Applicable)         $1,000,000 Aggregate
                                     Defense cost follows Schedule of Underlying Insurance
Liquor Liability                        Retained Limits
                                        $1,000,000 Wrongful Act
                                        $1,000,000 Aggregate
                                        Defense Costs Do Not Erode the Retained Limits listed above
Garage Keepers Legal Liability          (Where applicable) Retained Limits
                                        $1,000,000 Each Occurrence
                                        Defense costs do not erode the Retained Limits listed above

* A Self Insured (Retained Limit) Endorsement is made part of this policy that requires the underlying limits to be paid, whether by
the scheduled underlying insurance or otherwise, before the Umbrella coverage will respond.

--- Page 4 ---
Quotation Control Number: 10300000A
Schedule of Underlying Policies to which this Quotation applies:

COVERAGE                 General Liability 1
Carrier                  Sample Insurance Company
Limit                    $1,000,000 Each Occurrence
"""

FOOTNOTE = ("* A Self Insured (Retained Limit) Endorsement is made part of this policy that requires the underlying "
            "limits to be paid, whether by the scheduled underlying insurance or otherwise, before the Umbrella "
            "coverage will respond.")
FIELDS = ["Loss Run Valuation Date (Loss History - General Liability)",
          "Premium (Loss History - General Liability)",
          "# of Claims (Loss History - General Liability)",
          "Total Paid (Loss History - General Liability)",
          "Total Reserved (Loss History - General Liability)",
          "Loss Run Valuation Date (Loss History - General Liability)",
          "Loss Run Valuation Date (Loss History - General Liability)"]
AFI = ('Signed Application For Insurance ("AFI") and responses to the following questions (identified by AFI '
       'Section / Tab Name in parenethesis) that meet our underwriting guidelines:')
LOSS_RUNS = ("Upload Currently Valued General Liability Loss Runs for each of the last 3 years that the Insured "
             "has been in business. (Loss History - General Liability)")
UPLOAD_GL = ('Upload: Select the "Upload" button to attach one or more of the following (1) Quote, (2) Binder, '
             "(3) Policy Declarations Page. (Underlying Insurance / General Liability)")
EL_PREMIUM = "Premium (Underlying Insurance / Employers Liability)"
KEEP = ["In order to bind coverage, you must log in to UmbrellaPro, complete all subject-to items, and ensure "
        "that all sections show as completed.",
        "Any additional exclusions or restrictions of coverage applicable to the underlying policies will also "
        "apply to this umbrella and must be disclosed.",
        "Terrorism coverage is not optional and may not be rejected by the Insured.",
        "Premium is due no later than twenty (20) days from inception."]
# the Cherry Hospitality proposal's list, in its order
SUBS = [KEEP[0], FOOTNOTE, KEEP[1], AFI, LOSS_RUNS] + FIELDS + [UPLOAD_GL, EL_PREMIUM] + KEEP[2:]


def indication(premium):
    """What 'Add coverage' on the review screen makes, with Optional ticked and a premium typed in."""
    return {"carrier": "", "premium": premium, "total_premium": premium, "surplus_lines_tax": 0,
            "stamping_fee": 0, "coverage_limits": [], "deductibles": [], "forms_endorsements": [],
            "additional_coverages": [], "subjectivities": [], "optional": True}


def fresh(carrier="StarStone Specialty Insurance Company"):
    return {
        "client_info": {"named_insured": "Sample Hospitality, LLC", "effective_date": "12/23/2026"},
        "locations": [{"number": "1", "name": "Sample Inn", "address": "1100 N Sample St", "city": "Tulare",
                       "state": "CA", "zip": "93274"}],
        "coverages": {
            "general_liability": {
                "carrier": "Scottsdale Insurance Company", "premium": 42000, "total_premium": 44696.70,
                "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}],
                "forms_endorsements": [{"form_number": "CG 00 01", "description": "Commercial General Liability Coverage Form"}],
                "subjectivities": ["All requests to bind coverage must be in writing."]},
            "general_liability_alt_1": indication(61812),
            "umbrella": {
                "carrier": carrier, "premium": 7104.07, "total_premium": 7104.07,
                "limits": [{"description": "Per Occurrence", "limit": "$10,000,000"}],
                "underlying_insurance": [{"carrier": "Sample Insurance Company", "coverage": "General Liability 1",
                                          "limits": "$1,000,000 Each Occurrence"}],
                "tower_structure": [{"layer": "Primary", "carrier": carrier, "limits": "$10,000,000 xs Primary"}],
                "forms_endorsements": [{"form_number": "", "description": "Following Form Excess Liability Insurance Policy"}],
                "subjectivities": list(SUBS)},
            "active_assailant": indication(7800),
        },
    }


def blocks(data):
    with tempfile.TemporaryDirectory() as d:
        out = os.path.join(d, "p.docx")
        pg.generate_proposal(copy.deepcopy(data), out)
        doc = docx.Document(out)
        got = []
        for ch in doc.element.body.iterchildren():
            tag = ch.tag.split('}')[1]
            if tag == "p":
                t = Paragraph(ch, doc).text.strip()
                if t:
                    got.append(("P", t))
            elif tag == "tbl":
                got.append(("T", [[c.text.strip() for c in r.cells] for r in Table(ch, doc).rows]))
        return got


def paragraphs(b):
    return [v for k, v in b if k == "P"]


def subjectivities_of(b, heading_start):
    i = next(n for n, (k, v) in enumerate(b) if k == "P" and v.startswith(heading_start))
    out = []
    for k, v in b[i + 1:]:
        if k != "P" or not v.startswith("☐"):
            break
        out.append(v.lstrip("☐ ").strip())
    return out


def optional_table(b):
    i = next(n for n, (k, v) in enumerate(b) if k == "P" and v == "Recommended Optional Coverages")
    return next(v for k, v in b[i:] if k == "T")


def table_after(b, heading):
    i = next((n for n, (k, v) in enumerate(b) if k == "P" and v == heading), None)
    return None if i is None else b[i + 1][1]


# ── 1. the table, read from the quote ──────────────────────────────────────────────────────
got = su.read_minimum_requirements(QUOTE)
check(got is not None and len(got["rows"]) == 7, f"seven coverages read: {got and len(got['rows'])}")
rows = {r["coverage"]: r["limits"] for r in got["rows"]}
check(list(rows)[:4] == ["General Liability", "Automobile Liability", "Employee Benefits", "Employers Liability"],
      f"order kept: {list(rows)}")
check(rows["General Liability"] == ["$1,000,000 Per Occurrence*", "$2,000,000 General Aggregate*",
                                    "$1,000,000 Products/Completed Operations Aggregate*",
                                    "$1,000,000 Each Occurrence Personal & Advertising Injury",
                                    "Defense Costs Do Not Erode the Retained Limits listed above"],
      f"GL: the defense note that ran onto the last limit's line is its own entry: {rows['General Liability']}")
check(rows["Automobile Liability"][:2] == ["$1,000,000 CSL*", "$1,000,000 if Hired and Non-Owned*"], "auto limits")
check(rows["Employers Liability"][:3] == ["$500,000 Each Accident*", "$500,000 Disease Policy Limit*",
                                          "$500,000 Disease Each Employee"], "employers liability limits")
DO = "Non-Profit Directors & Officers Liability – (Solely for Condo & Co-Op Exposures; Where Applicable)"
check(DO in rows, f"the label wrapped over three lines is one label, 'Soley' tidied: {list(rows)}")
check(rows[DO] == ["Retained Limits", "$1,000,000 Wrongful Act", "$1,000,000 Aggregate",
                   "Defense cost follows Schedule of Underlying Insurance"], f"D&O values: {rows[DO]}")
check(rows["Liquor Liability"][0] == "Retained Limits" and "$1,000,000 Wrongful Act" in rows["Liquor Liability"],
      "liquor liability row, cut off in the screenshot, read in full")
GK = "Garage Keepers Legal Liability (Where applicable)"
check(GK in rows and rows[GK] == ["Retained Limits", "$1,000,000 Each Occurrence",
                                  "Defense costs do not erode the Retained Limits listed above"],
      f"garage keepers: '(Where applicable)' belongs to the label: {rows.get(GK)}")
check(got["footnote"] == FOOTNOTE, f"footnote joined over its two lines: {got['footnote']}")
std = su.standard_requirements()
check([(r["coverage"], r["limits"]) for r in std["rows"]] == [(r["coverage"], r["limits"]) for r in got["rows"]]
      and std["footnote"] == got["footnote"], "the standing table is the table the quote prints")

# the same table with its columns lost (single spaces), as an OCR copy gives it
flat = "\n".join(re.sub(r"\s{2,}", " ", ln).strip() for ln in QUOTE.split("\n"))
got_flat = su.read_minimum_requirements(flat)
check(got_flat is not None and got_flat["rows"] == got["rows"], "reads the same without the column spacing")
# a quote with different limits prints those limits
changed = QUOTE.replace("$500,000 Each Accident*", "$1,000,000 Each Accident*")
check(su.read_minimum_requirements(changed)["rows"][3]["limits"][0] == "$1,000,000 Each Accident*",
      "follows the quote when a limit changes")
check(su.read_minimum_requirements("Schedule of Underlying Policies\nGeneral Liability $1,000,000") is None,
      "no table, nothing read")
check(su.read_minimum_requirements(QUOTE[:QUOTE.index("Automobile Liability")] + "\n--- Page 4 ---\n") is None,
      "a table cut off after its first coverage is not used")

# ── 2. which lines are application entry fields ────────────────────────────────────────────
for f in FIELDS + ["Total Incurred (Loss History – General Liability)",
                   "☐  # of Claims (Loss History - General Liability)",
                   "Loss Run Valuation Date, Premium, # of Claims, Total Paid, Total Reserved (Loss History - General Liability)"]:
    check(su.is_loss_history_entry_field(su._norm(f)), f"entry field: {f}")
for f in (LOSS_RUNS, UPLOAD_GL, EL_PREMIUM, AFI, KEEP[0], "Currently valued loss runs for the last 5 years"):
    check(not su.is_loss_history_entry_field(su._norm(f)), f"not an entry field: {f[:60]}")
check(su.is_retained_limit_footnote(su._norm(FOOTNOTE)) and not su.is_retained_limit_footnote(su._norm(KEEP[1])),
      "the table's footnote is recognised")

# ── 3. the extraction passes on the Cherry Hospitality list ────────────────────────────────
d = fresh()
n1 = su.run_starstone_umbrella_pass(d, [{"filename": "GL Quote.pdf", "text": "COMMERCIAL GENERAL LIABILITY"},
                                        {"filename": "Sample_QUOTE.pdf", "text": QUOTE}])
n2 = sr.run_subjectivity_rules(d)
u = d["coverages"]["umbrella"]
subs = u["subjectivities"]
check(not any(f in subs for f in FIELDS) and not any("Total Paid" in s for s in subs),
      "the seven Loss History entry lines are off the list")
check(FOOTNOTE not in subs, "the table's footnote is off the list")
for k in (AFI, LOSS_RUNS, UPLOAD_GL, EL_PREMIUM, *KEEP):
    check(k in subs, f"kept: {k[:60]}")
answers = [s for s in subs if " Answer: " in s]
check(len(answers) == 9, f"nine application answers: {len(answers)}")
check([a.rsplit("Answer: ", 1)[1] for a in answers] == ["No", "No", "Yes", "Yes", "Yes", "Yes", "No", "No", "No"],
      f"answers as on the application: {[a.rsplit('Answer: ', 1)[1] for a in answers]}")
check("(1) Fatality, (2) Severe Burns" in answers[0] and "Any type of assault" in answers[0], "no prior serious claims")
check("exceed $300,000" in answers[1] and "over $100,000" in answers[1] and "$250,000" in answers[1], "GL loss thresholds")
check("Hold Harmless" in answers[2] and "maintenance of at least $1M" in answers[2], "vendor contracts, typo tidied")
check(answers[3] == "Does the Insured employ a Safety Director? Answer: Yes", answers[3])
check("exterior corridor" in answers[6] and "Trafficking" in answers[7] and "tenant" in answers[8], "last three")
i = subs.index(LOSS_RUNS)
check(subs[i + 1] == su.ANSWERS_LEAD_IN and subs[i + 2:i + 11] == answers and subs[i + 11] == UPLOAD_GL,
      "the answers follow the loss runs line, where the entry fields were")
check(u.get(su.ANSWERS_FLAG) is True, "marked as done")
req = u.get(su.REQUIREMENTS_KEY)
check(req and req["source"] == "quote" and req["source_file"] == "Sample_QUOTE.pdf" and len(req["rows"]) == 7,
      "the table is on the umbrella, read from the quote")
check(any("minimum underlying limits table read from 'Sample_QUOTE.pdf'" in n and "9 application answers" in n for n in n1), n1)
check(any("StarStone umbrella" in n and "left off 7 Loss History entry lines" in n and "footnote" in n for n in n2), n2)
check(all(n in d["warnings"] for n in n1 + n2), "notes reach the review screen")
check(d["coverages"]["general_liability"]["subjectivities"] == ["All requests to bind coverage must be in writing."],
      "General Liability untouched")

# running everything again changes nothing
before = copy.deepcopy(d["coverages"])
su.run_starstone_umbrella_pass(d, [{"filename": "Sample_QUOTE.pdf", "text": QUOTE}])
sr.run_subjectivity_rules(d)
check(d["coverages"]["umbrella"]["subjectivities"] == before["umbrella"]["subjectivities"], "idempotent")
check(d["coverages"]["umbrella"][su.REQUIREMENTS_KEY]["rows"] == before["umbrella"][su.REQUIREMENTS_KEY]["rows"],
      "the table is the same on a second run")

# a line taken off on the review screen stays off: the pass ran, so nothing is added back
d2 = copy.deepcopy(d)
d2["coverages"]["umbrella"]["subjectivities"] = [s for s in d2["coverages"]["umbrella"]["subjectivities"]
                                                if "Safety Director" not in s]
check("Safety Director" not in " ".join(subjectivities_of(blocks(d2), "Umbrella / Excess 1 — StarStone")),
      "an answer removed on the review screen is not printed")
# an answer edited there is kept as edited
d3 = copy.deepcopy(d)
d3["coverages"]["umbrella"]["subjectivities"] = [s.replace("exterior of the building)? Answer: No",
                                                           "exterior of the building)? Answer: Yes")
                                                 for s in d3["coverages"]["umbrella"]["subjectivities"]]
p3 = subjectivities_of(blocks(d3), "Umbrella / Excess 1 — StarStone")
check(sum("exterior corridor" in s for s in p3) == 1 and any("exterior corridor" in s and s.endswith("Answer: Yes") for s in p3),
      "an edited answer prints once, as edited")

# the quote's own wording of a question counts as that question
d4 = fresh()
d4["coverages"]["umbrella"]["subjectivities"] = [AFI, "Does the Insured employ a Safety Director? (General Questions)"]
su.run_starstone_umbrella_pass(d4, [])
s4 = d4["coverages"]["umbrella"]["subjectivities"]
check(sum("Safety Director" in s for s in s4) == 1 and sum(" Answer: " in s for s in s4) == 8,
      "a question the quote already lists is not added twice")
check(d4["coverages"]["umbrella"][su.REQUIREMENTS_KEY]["source"] == "standard"
      and any("REVIEW REQUIRED" in w and "standard StarStone table" in w for w in d4["warnings"]),
      "no table in the quote text: the standing table, with a review note")

# ── 4. other carriers ──────────────────────────────────────────────────────────────────────
d5 = fresh("Kinsale Insurance Company")
check(su.run_starstone_umbrella_pass(d5, [{"filename": "q.pdf", "text": QUOTE}]) == [], "another umbrella carrier: no pass")
sr.run_subjectivity_rules(d5)
s5 = d5["coverages"]["umbrella"]["subjectivities"]
check(not any(" Answer: " in s for s in s5) and su.REQUIREMENTS_KEY not in d5["coverages"]["umbrella"],
      "no answers and no table on another carrier's umbrella")
check(not any(f in s5 for f in FIELDS) and FOOTNOTE in s5,
      "the application's entry fields come off any umbrella; the footnote stays where no table prints")
d6 = fresh()
d6["coverages"]["general_liability"]["carrier"] = "StarStone National Insurance Company"
d6["coverages"]["general_liability"]["subjectivities"] = list(FIELDS[:2]) + [FOOTNOTE]
d6["coverages"]["umbrella"]["carrier"] = "PartnerRe Insurance Solutions Bermuda Ltd."
su.run_starstone_umbrella_pass(d6, [{"filename": "q.pdf", "text": QUOTE}])
sr.run_subjectivity_rules(d6)
check(d6["coverages"]["general_liability"]["subjectivities"] == FIELDS[:2] + [FOOTNOTE], "StarStone on a GL line: untouched")
check(su.is_starstone_umbrella("umbrella", {"carrier": "StarStone National Insurance Company"})
      and su.is_starstone_umbrella("umbrella_layer_2", {"carrier": "Star Stone Specialty Ins Co"})
      and not su.is_starstone_umbrella("excess_liquor_liability", {"carrier": "StarStone National Insurance Company"}),
      "StarStone National and Specialty, umbrella and excess lines only")
check(su.minimum_requirements_for("umbrella_layer_2", {"carrier": "StarStone National Insurance Company"}) is None,
      "a higher StarStone layer does not get the standing table")
d11 = fresh()
d11["coverages"]["umbrella_layer_2"] = {"carrier": "StarStone National Insurance Company", "premium": 3000,
                                        "total_premium": 3000, "subjectivities": list(FIELDS[:3]) + [KEEP[3]],
                                        "limits": [{"description": "Each Occurrence", "limit": "$5,000,000"}]}
su.run_starstone_umbrella_pass(d11, [{"filename": "Sample_QUOTE.pdf", "text": QUOTE}])
sr.run_subjectivity_rules(d11)
l2 = d11["coverages"]["umbrella_layer_2"]
check(su.REQUIREMENTS_KEY in d11["coverages"]["umbrella"] and su.REQUIREMENTS_KEY not in l2,
      "two StarStone layers: the table goes on the lead umbrella only")
check(not any(f in l2["subjectivities"] for f in FIELDS) and sum(" Answer: " in x for x in l2["subjectivities"]) == 9,
      "the higher layer's list is cleaned and carries the answers too")
check(sum(p == su.REQUIREMENTS_TITLE for p in paragraphs(blocks(d11))) == 1, "the table prints once for the tower")
d12 = {"coverages": {"umbrella": {"carrier": "Kinsale Insurance Company", "premium": 1, "total_premium": 1},
                     "umbrella_layer_2": {"carrier": "StarStone National Insurance Company", "premium": 1,
                                          "total_premium": 1, "subjectivities": []}}}
su.run_starstone_umbrella_pass(d12, [{"filename": "Sample_QUOTE.pdf", "text": QUOTE}])
check(d12["coverages"]["umbrella_layer_2"].get(su.REQUIREMENTS_KEY, {}).get("source") == "quote"
      and su.prints_minimum_requirements("umbrella_layer_2", d12["coverages"]["umbrella_layer_2"]),
      "a StarStone quote filed as a higher layer keeps the table its own text prints")
d13 = {"coverages": {"umbrella": {"carrier": "Kinsale Insurance Company", "premium": 1, "total_premium": 1},
                     "umbrella_layer_2": {"carrier": "StarStone National Insurance Company", "premium": 1,
                                          "total_premium": 1, "subjectivities": []}}}
su.run_starstone_umbrella_pass(d13, [])
check(su.REQUIREMENTS_KEY not in d13["coverages"]["umbrella_layer_2"] and not any("REVIEW" in w for w in d13.get("warnings", [])),
      "a higher StarStone layer with no table in its quote gets none, and no review note")

# ── 5. the proposal ────────────────────────────────────────────────────────────────────────
b = blocks(d)
ps = paragraphs(b)
check("Umbrella / Excess Liability Coverage" in ps and "General Liability Coverage" in ps, "quoted coverages keep their sections")
check(not any(p.startswith("General Liability Coverage — ") for p in ps), "no placeholder section for General Liability (Option 2)")
check("Active Assailant Coverage" not in ps, "no placeholder section for Active Assailant")
opt = optional_table(b)
check(opt[0] == ["Coverage", "Carrier", "Premium Indication"] and [r[0] for r in opt[1:]] == ["General Liability (Option 2)", "Active Assailant"]
      and [r[2] for r in opt[1:]] == ["$61,812.00", "$7,800.00"], f"both stay under Recommended Optional Coverages: {opt}")
summary = next(v for k, v in b if k == "T" and v and v[0][:2] == ["Coverage", "Carrier"])
check([r[0] for r in summary[1:]] == ["General Liability", "Umbrella / Excess 1", "Total"] and summary[-1][-1] == "$51,800.77",
      f"Premium Summary and its total do not change: {summary}")
t = table_after(b, su.REQUIREMENTS_TITLE)
check(t is not None and t[0] == ["Coverage", "Minimum Retained Limit"] and len(t) == 8, f"the table prints: {t and len(t)}")
check(t[1][0] == "General Liability" and t[1][1].split("\n")[0] == "$1,000,000 Per Occurrence*" and len(t[1][1].split("\n")) == 5,
      "one limit per line in the cell")
check(t[2][1].split("\n")[0] == "$1,000,000 CSL*", f"CSL keeps its capitals beside the footnote mark: {t[2][1]!r}")
check(t[6][0] == "Liquor Liability" and t[7][0] == GK, "all seven coverages")
j = next(n for n, (k, v) in enumerate(b) if k == "P" and v == su.REQUIREMENTS_TITLE)
check(b[j + 2] == ("P", FOOTNOTE), "footnote under the table")
order = [v for k, v in b[j - 3:j + 4] if k == "P"]
check(b[j - 2] == ("P", "Underlying Insurance") and b[j + 3] == ("P", "Umbrella Tower Structure"),
      f"between Underlying Insurance and the tower: {order}")
check(sum(p == su.REQUIREMENTS_TITLE for p in ps) == 1, "printed once")
printed = subjectivities_of(b, "Umbrella / Excess 1 — StarStone")
check(printed == d["coverages"]["umbrella"]["subjectivities"], "Binding Subjectivities print the cleaned list")
check(not any("Loss Run Valuation Date" in p or "Total Reserved" in p for p in ps), "no entry field anywhere in the proposal")
check(sum(FOOTNOTE in p for p in ps) == 1, "the footnote prints once, under the table")

# a session that never went through the pass (extracted before the rule, or the line was typed in)
b7 = blocks(fresh())
p7 = subjectivities_of(b7, "Umbrella / Excess 1 — StarStone")
check(sum(" Answer: " in s for s in p7) == 9 and not any(f in p7 for f in FIELDS) and FOOTNOTE not in p7,
      "generator safety net: answers added, entry fields and footnote off")
t7 = table_after(b7, su.REQUIREMENTS_TITLE)
check(t7 is not None and len(t7) == 8 and t7[4][1].split("\n")[0] == "$500,000 Each Accident*", "generator safety net: standing table")
b8 = blocks(fresh("Kinsale Insurance Company"))
check(su.REQUIREMENTS_TITLE not in paragraphs(b8), "no table on another carrier's umbrella")

# ── 6. optional coverages: quotes only ─────────────────────────────────────────────────────
check(pg._is_optional_placeholder(indication(7800)), "a premium indication ticked Optional")
c = indication(7800)
c.update(carrier="Hiscox Insurance Company", policy_number="TBD", am_best_rating="A (XV)")
check(pg._is_optional_placeholder(c), "a carrier name alone does not make it a quote")
c = indication(7800)
c["optional"] = False
check(not pg._is_optional_placeholder(c), "not optional: not a placeholder")
for field, value in (("limits", [{"description": "Each Event", "limit": "$1,000,000"}]),
                     ("coverage_limits", [{"description": "Each Event", "limit": "$1,000,000"}]),
                     ("forms_endorsements", [{"form_number": "AA 100", "description": "Active Assailant Coverage Form"}]),
                     ("deductibles", [{"description": "Each Event", "amount": "$5,000"}]),
                     ("subjectivities", ["Signed application"]),
                     ("policy_period", "12/23/2026 - 12/23/2027")):
    c = indication(7800)
    c[field] = value
    check(not pg._is_optional_placeholder(c), f"an optional coverage with {field} is a quote")
d9 = fresh()
d9["coverages"]["active_assailant"].update(
    carrier="Hiscox Insurance Company", limits=[{"description": "Each Event", "limit": "$1,000,000"}],
    forms_endorsements=[{"form_number": "AA 100", "description": "Active Assailant Coverage Form"}])
b9 = blocks(d9)
check("Active Assailant Coverage" in paragraphs(b9), "an optional coverage read from a quote keeps its section")
check(not any(p.startswith("General Liability Coverage — ") for p in paragraphs(b9)), "the indication beside it still has none")
opt9 = optional_table(b9)
check([r[0] for r in opt9[1:]] == ["General Liability (Option 2)", "Active Assailant"], "both listed as optional")
d10 = fresh()
d10["coverages"]["active_assailant"]["optional"] = False
check("Active Assailant Coverage" in paragraphs(blocks(d10)), "a line that is not optional prints as before")

# ── wiring ─────────────────────────────────────────────────────────────────────────────────
ext = open(os.path.join(ROOT, "proposal_extractor.py"), encoding="utf-8").read()
check(ext.index('("starstone_umbrella", "run_starstone_umbrella_pass")') < ext.index('("subjectivity_rules", "run_subjectivity_rules")'),
      "the StarStone pass runs before the subjectivity rules")
gen = open(os.path.join(ROOT, "proposal_generator.py"), encoding="utf-8").read()
check("minimum_requirements_for(coverage_key, cov)" in gen and "standing_subjectivities" in gen
      and "_is_optional_placeholder(cov)" in gen, "the generator calls all three")

print(f"starstone_umbrella_test: {PASS} checks passed")
