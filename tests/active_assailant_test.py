"""Active Assailant / Deadly Weapons Protection quotes are their own line; Julie Light on the roster
(Cherry Hospitality LLC, Dec 22 2026).

Run from the repo root:  python3 tests/active_assailant_test.py
Self-contained: a quote in the layout Beazley prints (stand-in names). No OpenAI calls.

Stefan: "Why didn't active assailant read on the cherry upload?" The Beazley Deadly Weapons
Protection quote went up with the GL and umbrella quotes at 2:39 pm. The log shows the model
read it ("terrorism: carrier=Beazley Excess and Surplus Insurance, Inc., premium=7650") and
filed it under Terrorism / TRIA:

  * the prompt had no Active Assailant coverage, and its classification rule sent
    "terrorism/TRIA/certified acts of terrorism/active assailant" policies to "terrorism"
  * the page scorer had dropped two pages of the quote itself (insurer and named insured, score
    -1; "Endorsements Effective at Inception", score -4) and kept 40 pages of policy wording

Also Dec 22: "add Julie Light julie.light@hubinternational.com. Remove Becca Hanes."
"""
import copy
import os
import re
import sys
import tempfile
import types

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ.setdefault("OPENAI_API_KEY", "test")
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

import active_assailant as aa  # noqa: E402
import coverage_recovery as cr  # noqa: E402
import proposal_extractor as pe  # noqa: E402
import proposal_generator as pg  # noqa: E402
import subjectivity_rules as sr  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── the quote's text, pages 2 to 9 as pdftotext -layout gives them ─────────────────────────
QUOTE = """--- Page 2 ---
Beazley | Deadly Weapons Protection | Quote | Page 1

           Deadly Weapons Protection Insurance Quote
QUOTE ISSUED: 04-Dec-2026

RE:     Riverbend Management Inc
        INSURANCE QUOTE: Deadly Weapons Protection

Dear Dana,

In accordance with your request for a proposal and based on the information submitted, we are pleased
to offer the following quote.

Thank you so much for providing us with the opportunity to offer a proposal. Please do not hesitate to
contact us should you have any questions.

We look forward to working with you.

QUOTEDEADLYWEAPONSPROTECTION 042022 ed.

--- Page 3 ---
Beazley | Deadly Weapons Protection | Quote | Page 2

Limits, Retentions and Premium
Quote Option 1

100% Premium:                             USD 7,650 annual

Sum Insured

Each and every loss occurrence of a       USD 1,000,000
Deadly Weapon Event:

In the Annual Aggregate:                  USD 1,000,000

Sublimit:                                 As per attached Declarations Page

Deductible

Each and every loss occurrence of a       USD 10,000
Deadly Weapon Event:

Conditions Applicable to Each Option

Beazley Line:                          100%

Crisis Risk:                           Including prevention and response services
                                       coordinated by CrisisRisk
                                       Details of response and risk management services in
                                       attached Beazley Deadly Weapons Protection brochure,
                                       inclusive of the following:
                                            · Post Underwriting Review to analyze and
                                              evaluate the security protocols of the insured as
                                              well as highlight any current exposures, threats
                                              and dangers.
                                            · Action Plan Webinars that covers issues such as
                                              incident awareness, how to respond to an
                                              incident and creating an emergency action plan,
                                              etc.
                                            · Access to our Deadly Weapons Protection
                                              Portal that includes case studies, thought
                                              leadership, and will give assistance with creating
                                              an active shooter plan.

QUOTEDEADLYWEAPONSPROTECTION 042022 ed.

--- Page 4 ---
Beazley | Deadly Weapons Protection | Quote | Page 3

Subjectivities:                                  No circumstances / losses / threats / incidents / violent
                                                 events / criminal events at any scheduled location(s) at
                                                 time of binding within the last 5 years, whether a claim
                                                 was made or not. This included all incidents regardless
                                                 of cause i.e. armed robberies, domestic violence and
                                                 gang violence. For the avoidance of doubt this also
                                                 includes all events whether insured or not.

                                                 Contact person for Crisis Risk to reach out to in the
                                                 event of an order.

                                                 Fully completed application form prior to binding.

Comments:         Wording: DWP Policy including business interruption

                  Period: 12 months

                  Locations: 1100 N Sample St, Tulare, CA 93274

                  Exposure:

                  30 total employees
                  90 total guest rooms
                  Business interruption: $2,500,000 annual revenues

QUOTEDEADLYWEAPONSPROTECTION 042022 ed.

--- Page 5 ---
Beazley | Deadly Weapons Protection | Quote | Page 4

General Information
Quote Effective Date:                 04-Dec-2026

Broker:                               Dana Broker
                                      Sample Wholesale Brokerage, LLC - Chicago, IL
                                      1 Sample Plaza
                                      Ste 100
                                      Chicago, IL 60601

Named Insured:                        Riverbend Management Inc and as stated in the attached schedule of
                                      Named Insureds (if applicable).

Principal Address:                    100 Sample Avenue
                                      Suite 100
                                      Sacramento, CA 95800

Insurer:                              Beazley Excess and Surplus Insurance, Inc.

Policy Information
Policy Period:                        From: (TBD) To: (TBD)

Retroactive Date (with respect to 23-Dec-2026
Section A only):
                                  All dates at 12:01 AM Local Standard Time at the Principal Address

Policy Form(s):                       F00857 042022 ed.

Policyholder Disclosure Notice of Terrorism Insurance Coverage (Endorsement Attached):
This policy provides coverage, for no additional charge, for loss arising out of “Certified Acts of Terrorism”,
as that term is defined in The Terrorism Risk Insurance Act of 2002, as amended. See your policy for
complete information regarding this coverage.

This quote will remain in effect for 30 days from the date of issue.

The above quote is on the basis of 100% Beazley Excess and Surplus Insurance, Inc. paper which is rate
A (Excellent) by A.M. Best.

This quote is through a surplus lines carrier on whose behalf we are authorized to act. Compliance with
applicable laws including filings and payment of taxes and fees is the responsibility of the insured, the
insurance agent or insurance broker. If coverage is bound, please advise the license number of the
producer making the filing.

This quote is strictly conditioned upon no material change in risk occurring between the date of this letter
and the inception date of the proposed policy (including any claim or notice of circumstances which may
reasonably be expected to give rise to a claim under any policy of which the policy being proposed by this
letter is a renewal or replacement). In the event of such change of risk, the Insurer may in its sole

QUOTEDEADLYWEAPONSPROTECTION 042022 ed.

--- Page 6 ---
Beazley | Deadly Weapons Protection | Quote | Page 5

discretion, whether or not this offer has already been accepted by the Insured, modify and/or withdraw
this offer.

Please be advised that if coverage is bound, premium must be remitted by the due date on the invoice.

Endorsements Effective at Inception
1.   A01863 012024 ed.           Nuclear Incident Exclusion Clause-Liability-Direct (Broad) (U.S.A.)
2.   A01864 012024 ed.           Radioactive Contamination Exclusion Clause-Liability-Direct (U.S.A.)
3.   A01862CA 012024 ed.         California Surplus Lines Disclosure Statement (Pre Bind)
4.   A01861CA 012024 ed.         California Surplus Lines Notice 1 (Post Bind)
5.   E14628 112021 ed.           Cap On Losses Arising Out of Certified Act of Terrorism
6.   E14627 012021 ed.           Policyholder Disclosure Notice of Terrorism Insurance Coverage
7.   E15409 052022 ed.           Business Interruption Extension Endorsement
                                 •   Each and Every Loss Occurrence Limit: Option-1 USD 1,000,000

QUOTEDEADLYWEAPONSPROTECTION 042022 ed.

--- Page 7 ---
Beazley | Deadly Weapons Protection | Policy | Page 1

Declarations
NOTICE: THE INSURANCE UNDER SECTION A ‘LIABILITY TO INSURED PERSON(S)’ ONLY IS
PROVIDED ON A CLAIMS MADE AND REPORTED BASIS. THE COVERAGE PROVIDED BY THIS
SECTION IS LIMITED TO ONLY THOSE CLAIMS WHICH ARISE FROM A DEADLY WEAPON EVENT
THAT OCCURS AFTER THE RETROACTIVE DATE STATED IN THE DECLARATIONS AND WHICH
ARE FIRST MADE AGAINST YOU AND REPORTED TO US WITHIN THE PERIOD OF INSURANCE AND
IN NO EVENT LONGER THAN NINETY (90) DAYS AFTER THE EXPIRY IN ACCORDANCE WITH THE
TERMS OF THIS POLICY

These Declarations along with the statements contained in the information and materials provided to the
Insurance Company in connection with the underwriting and issuance of this Policy, and the Policy with
endorsements shall constitute the contract between the Named Insured and the Insurance Company.

Policy Number:

Policy Form(s):                      F00857 042022 ed.

1. Named Insured:                    Riverbend Management Inc and as stated in the attached schedule of
                                     Named Insureds (if applicable).

2. Principal Address:                100 Sample Avenue
                                     Suite 100
                                     Sacramento, CA 95800

3. Policy Period:                    From: (TBD)

                                     To:     (TBD)

    Retroactive Date (with           23-Dec-2026
    respect to Section A only):
                                     All dates at 12:01 AM Local Standard Time at the Principal Address

4. Main Location of the Named        100 Sample Avenue
   Insured:                          Suite 100
                                     Sacramento, CA 95800

                                     Including the schedule of locations (if applicable) as stated within
                                     the Named Insured’s application form, attached herein and as kept
                                     on file with us.

5.a. Policy Limit of Liability and   Please see Quote Options
     Policy Aggregate Limit:

5.b.Limits of Insurance for each     Except with respect to event responder fees where applicable, the
    Section of this Policy:          following limits of insurance are included within, not in addition to, the
                                     Policy Limit of Liability and Policy Aggregate Limit amounts
                                     stated in 5.a above

  (i)     Section A, Liability to    As per Sum Insured amounts displayed under various Quote Options
          Insured Person(s):         included in this document.

F00856
042022 ed.
Date Issued: 04-Dec-2026 10:29:49 AM

--- Page 8 ---
Beazley | Deadly Weapons Protection | Policy | Page 2

 (ii)     Section B, Property     As per Sum Insured amounts displayed under various Quote Options
          Damage:                 included in this document.

 (iii)    Section C, Medical      USD 25,000           each eligible person, each and every loss
          Expenses:                                    occurrence of a deadly weapon event,

                                  As per Sum Insured amounts displayed under various Quote Options
                                  included in this document unless the sum insured exceeds USD
                                  10,000,000. If Sum Insured is greater than USD 10,000,000 then this
                                  aggregate limit defaults to USD 10,000,000

 (iv)     Section D, Accidental   USD 50,000           each eligible person, each and every loss
          Death &                                      occurrence of a deadly weapon event,
          Dismemberment:
                                  As per Sum Insured amounts displayed under various Quote Options
                                  included in this document unless the sum insured exceeds USD
                                  10,000,000. If Sum Insured is greater than USD 10,000,000 then this
                                  aggregate limit defaults to USD 10,000,000

 (v)      Section E, Crisis    As per Sum Insured amounts displayed under various Quote Options
          Management Services: included in this document.

                                  Except with respect to certain expense costs incurred solely at our
                                  discretion, as more fully described in Coverage of Section E, are
                                  limited as below:

                                  USD 250,000          each and every loss occurrence of a deadly
                                                       weapon event,

                                  USD 1,000,000        in the aggregate.

 (vi)     Section F,              Event responder fees will be in addition to the Policy Limit of
          Circumstance:           Liability and Policy Aggregate Limit stated in 5.a above.

 (vii)    Section G, Counselling USD 250,000           each and every loss occurrence of a deadly
          Services:                                    weapon event, and

                                  USD 15,000           each insured person and each of their
                                                       immediate family members,

                                  USD 1,000,000        in the aggregate.

 (viii)   Section H, Funeral      USD 250,000          each and every loss occurrence of a deadly
          Expenses:                                    weapon event, and

                                  USD 15,000           each deceased person,

                                  USD 1,000,000        in the aggregate.

6. Deductible:                    Please see Quote Options

F00856
042022 ed.
Date Issued: 04-Dec-2026 10:29:49 AM

--- Page 9 ---
Beazley | Deadly Weapons Protection | Policy | Page 3

7. Premium for Period of         (annual) Please see Quote Options
   Insurance:

9. Premium Payment Terms:        Due within 45 days of the inception as per the Premium Payment
                                 Clause of the Deadly Weapons Protection Insurance Policy.

10. Taxes Payable by Insured     None.
    and Administered by
    Insurers:

11. Deadly Weapon Event(s)       In accordance with General Policy Claims Conditions of the Deadly
    Notification:                Weapons Protection Insurance Policy, notification to:

                                 Event Responder:        CrisisRisk Strategies LLC
                                                         492 Old Sackett Road
                                                         Rockhill,
                                                         New York,
                                                         NY 12775
                                                         United States of America

                                                         Website:       www.crisisrisk.com
                                                         Email:         DWP@crisisrisk.com
                                                         24-hour/7-day Telephone Number:
                                                         860-677-3790

12. Service of Suit Nominee:     Service of process in any suit shall be made upon:

                                 CT Corporation System
                                 357 E. Center St., Ste. 2J
                                 Manchester, CT 06040-4471

13. Law of Jurisdiction:         Law:            New York, United States of America

                                 Jurisdiction:   As determined by Service of Suit condition of the
                                                 Deadly Weapons Protection Insurance Policy

14. Arbitration:                 Seat:           New York, United States of America

                                 Rules:          As expressed in Arbitration condition of the Deadly
                                                 Weapons Protection Insurance Policy

15. Insurance Company:           Beazley Excess and Surplus Insurance, Inc.

Endorsements effective at inception: 1.     A01863 012024 ed.   Nuclear Incident Exclusion
                                                                Clause-Liability-Direct (Broad)
                                                                (U.S.A.)
                                       2.   A01864 012024 ed.   Radioactive Contamination
                                                                Exclusion Clause-Liability-Direct
                                                                (U.S.A.)
                                       3.   A01862CA 012024 ed. California Surplus Lines
                                                                Disclosure Statement (Pre Bind)

F00856
042022 ed.
Date Issued: 04-Dec-2026 10:29:49 AM"""

FNAME = "Sample Hospitality, LLC - Beazley DWP Quote (12.23.26-12.23.27).pdf"
BEAZLEY = "Beazley Excess and Surplus Insurance, Inc."
ITEMS = [{"filename": "Sample GL Quote.pdf", "text": "COMMERCIAL GENERAL LIABILITY COVERAGE PART\nEach Occurrence $1,000,000"},
         {"filename": FNAME, "text": QUOTE}]
PAGES = {int(m.group(1)): m.group(2) for m in re.finditer(r"--- Page (\d+) ---\n(.*?)(?=\n--- Page \d+ ---|\Z)", QUOTE, re.S)}

# What the live generator returned for the Cherry Hospitality upload: the quote, under terrorism.
AS_TERRORISM = {
    "carrier": BEAZLEY, "carrier_admitted": False, "am_best_rating": "N/A", "premium": 7650, "taxes_fees": 0,
    "total_premium": 7650,
    "limits": [{"description": "Certified Acts of Terrorism", "limit": "Included"},
               {"description": "Non-Certified Acts / Active Assailant", "limit": "$1,000,000"}],
    "liability_extension": {"title": "", "limit": ""},
    "additional_coverages": [{"description": "Medical Expenses", "limit": "$25,000"}],
    "forms_endorsements": [{"form_number": "F00857 042022", "description": "Deadly Weapons Protection Insurance Policy"},
                           {"form_number": "E15409 052022", "description": "Business Interruption Extension Endorsement"},
                           {"form_number": "", "description": "Deadly Weapons Protection Declarations"}],
    "subjectivities": ["Fully completed application form prior to binding.", "Quotes are valid for 30 days."],
}


def base(named_insured="Sample Hospitality, LLC"):
    return {
        "client_name": named_insured,          # typed on the upload screen
        "client_info": {"named_insured": named_insured, "dba": "Sample Inn and Suites", "effective_date": "12/23/2026"},
        "locations": [{"number": "1", "name": "Sample Inn", "address": "1100 N Sample St", "city": "Tulare",
                       "state": "CA", "zip": "93274"}],
        "coverages": {"general_liability": {
            "carrier": "Scottsdale Insurance Company", "premium": 42000, "total_premium": 44696.70,
            "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}],
            "forms_endorsements": [{"form_number": "CG 00 01", "description": "Commercial General Liability Coverage Form"}],
            "subjectivities": ["All requests to bind coverage must be in writing."]}},
        "warnings": [],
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


def table_after(b, heading, start=0):
    i = next((n for n, (k, v) in enumerate(b) if n >= start and k == "P" and v == heading), None)
    return None if i is None else next(v for k, v in b[i:] if k == "T")


# ── 1. the page scorer keeps the quote's own pages ─────────────────────────────────────────
for n in (2, 3, 4, 5, 6):
    check(pe._score_page(PAGES[n]) >= 50, f"quote page {n} is never dropped (score {pe._score_page(PAGES[n])})")
check(pe._score_page(PAGES[9]) >= 50, "the declarations page with the endorsements list is kept")
wording = ("Beazley | Deadly Weapons Protection | Policy | Page 9\n\nwhichever is less; and we shall have the right to withdraw "
           "from further defense of the claim by tendering control of said defense to you. " * 6)
check(pe._score_page(wording) < 50, "a page of policy wording is not marked critical")
check(pe._score_page("COMMERCIAL GENERAL LIABILITY\nThis page intentionally says nothing about a quote | page") < 50,
      "an ordinary page is not marked critical")

# ── 2. which files are active assailant quotes ─────────────────────────────────────────────
check(aa.is_active_assailant_quote(QUOTE, FNAME) and aa.is_beazley_dwp(QUOTE), "the Beazley quote")
check(aa.is_active_assailant_quote(QUOTE, "quote.pdf"), "whatever the file is called")
TERROR = ("AEGIS Terror Shield\nTerrorism and Sabotage Insurance Quotation\nSum Insured USD 5,000,000\n"
          "Active Assailant extension: USD 1,000,000 each event\n" + "Active assailant cover applies. " * 8)
check(not aa.is_active_assailant_quote(TERROR, "AEGIS Terror Shield Quote.pdf"),
      "a terrorism and sabotage quote with an active assailant extension is not one")
check(not aa.is_active_assailant_quote("COMMERCIAL GENERAL LIABILITY\nAssault and battery sublimit", "GL Quote.pdf"), "a GL quote is not one")
check(aa.is_active_assailant_quote("Active Shooter Insurance Quotation\n" + "active shooter event " * 6, "quote.pdf"),
      "another carrier's active shooter quote")
check(cr.classify_file(QUOTE, FNAME) == {"active_assailant": cr.classify_file(QUOTE, FNAME).get("active_assailant")}
      and cr.classify_file(QUOTE, FNAME)["active_assailant"] >= 3, f"the recovery net knows the file: {cr.classify_file(QUOTE, FNAME)}")
check("active_assailant" not in cr.classify_file(TERROR, "AEGIS Terror Shield Quote.pdf"), "and does not take a terrorism quote for one")
check(cr._has_line({"active_assailant": {"carrier": BEAZLEY}}, "active_assailant")
      and not cr._has_line({"terrorism": {"carrier": BEAZLEY}}, "active_assailant"), "a terrorism line does not satisfy it")

# ── 3. what the quote prints ───────────────────────────────────────────────────────────────
f = aa.read_beazley_dwp(QUOTE)
check(f["carrier"] == BEAZLEY and f["carrier_admitted"] is False and f["am_best_rating"] == "A (Excellent)", f"insurer: {f.get('carrier')}")
check(f["premium"] == 7650 and len(f["options"]) == 1, f"premium: {f.get('premium')}")
check(f["limits"] == [{"description": "Each Deadly Weapon Event", "limit": "$1,000,000"},
                      {"description": "Annual Aggregate", "limit": "$1,000,000"}], f"limits: {f.get('limits')}")
check(f["deductibles"] == [{"description": "Each Deadly Weapon Event", "amount": "$10,000"}], f"deductible: {f.get('deductibles')}")
check(f["policy_form"] == "Deadly Weapons Protection Insurance Policy (F00857 042022 ed.)" and f["retroactive_date"] == "23-Dec-2026",
      f"policy form and retroactive date: {f.get('policy_form')} / {f.get('retroactive_date')}")
subs = {r["description"]: r["limit"] for r in f["additional_coverages"]}
check(subs.get("Medical Expenses") == "$25,000 Each Eligible Person"
      and subs.get("Accidental Death & Dismemberment") == "$50,000 Each Eligible Person", f"each-person sublimits: {subs}")
check(subs.get("Crisis Management - Other Expense Costs at the Insurer's Discretion") == "$250,000 Each Event / $1,000,000 Aggregate"
      and subs.get("Crisis Management Services") == "Included in the Policy Limit", "crisis management")
check(subs.get("Counselling Services") == "$250,000 Each Event / $15,000 Each Person / $1,000,000 Aggregate", "counselling")
check(subs.get("Funeral Expenses") == "$250,000 Each Event / $15,000 Each Deceased Person / $1,000,000 Aggregate", "funeral")
check(subs.get("Business Interruption Extension") == "$1,000,000 Each Event"
      and subs.get("Circumstance (Event Responder Fees)") == "In Addition to the Policy Limit", f"BI extension and circumstance: {subs}")
check(not any("10,000,000" in v for v in subs.values()), "the $10,000,000 cap wording is not taken for a sublimit")
forms = [(r["form_number"], r["description"]) for r in f["forms_endorsements"]]
check(len(forms) == 8 and forms[0] == ("F00857 042022 ed.", "Deadly Weapons Protection Insurance Policy"), f"policy form first: {forms[:1]}")
check(forms[1] == ("A01863 012024 ed.", "Nuclear Incident Exclusion Clause-Liability-Direct (Broad) (U.S.A.)")
      and forms[7] == ("E15409 052022 ed.", "Business Interruption Extension Endorsement"), f"endorsements 1 and 7: {forms[1]}, {forms[7]}")
check(len(f["subjectivities"]) == 3 and f["subjectivities"][0].startswith("No circumstances / losses / threats")
      and f["subjectivities"][0].endswith("whether insured or not.")
      and f["subjectivities"][2] == "Fully completed application form prior to binding.", f"subjectivities: {f.get('subjectivities')}")
check(f["quote_named_insured"] == "Riverbend Management Inc", f"named insured on the quote: {f.get('quote_named_insured')}")
check("Wholesale" not in repr(f) and "Dana" not in repr(f), "nothing about the wholesaler is read")
# the text the server had before the scorer fix: pages 5 and 6 missing
partial = "\n".join(f"--- Page {n} ---\n{PAGES[n]}" for n in (2, 3, 4, 7, 8, 9))
fp = aa.read_beazley_dwp(partial)
check(fp["premium"] == 7650 and fp["limits"] == f["limits"] and len(fp["forms_endorsements"]) < 8, "a text missing two pages still gives the figures")
two = QUOTE.replace("Conditions Applicable to Each Option",
                    "Quote Option 2\n\n100% Premium:        USD 11,900 annual\n\nSum Insured\n\nEach and every loss occurrence of a   USD 2,000,000\n"
                    "Deadly Weapon Event:\n\nIn the Annual Aggregate:    USD 2,000,000\n\nDeductible\n\nEach and every loss occurrence of a   USD 10,000\n"
                    "Deadly Weapon Event:\n\nConditions Applicable to Each Option")
f2 = aa.read_beazley_dwp(two)
check(len(f2["options"]) == 2 and f2["premium"] == 7650 and f2["limits"][0]["limit"] == "$1,000,000"
      and f2["options"][1] == {"option": 2, "premium": 11900, "each_event": 2000000, "aggregate": 2000000, "deductible": 10000},
      f"two quote options: {f2.get('options')}")
check(aa.read_beazley_dwp("COMMERCIAL GENERAL LIABILITY") == {}, "another quote reads as nothing")

# ── 4. the pass ────────────────────────────────────────────────────────────────────────────
# a. the Cherry Hospitality result: the quote came back under terrorism
d = base()
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
n1 = aa.run_active_assailant_pass(d, ITEMS)
c = d["coverages"].get("active_assailant")
check(c is not None and "terrorism" not in d["coverages"], f"moved to its own line: {list(d['coverages'])}")
check(c["carrier"] == BEAZLEY and c["premium"] == 7650 and c["total_premium"] == 7650 and c["am_best_rating"] == "A (Excellent)", "carrier and premium")
check(c["limits"] == f["limits"] and c["deductibles"] == f["deductibles"] and c["additional_coverages"] == f["additional_coverages"],
      "terrorism-shaped rows replaced by what the quote prints")
check("liability_extension" not in c, "the terrorism liability extension slot is gone")
cf = [x["form_number"] or x["description"] for x in c["forms_endorsements"]]
check(cf[:8] == [x[0] for x in forms] and cf[8:] == ["Deadly Weapons Protection Declarations"],
      f"the quote's eight forms once each, then the one only the model listed: {cf}")
check(c["subjectivities"] == f["subjectivities"], "subjectivities as the quote prints them")
check(c["summary_rows"] == [{"label": "Liability to Insured Persons (Section A)",
                             "value": "Claims made and reported; retroactive date 23-Dec-2026"}], f"summary row: {c.get('summary_rows')}")
check(c["_source_file"] == FNAME, "source file noted")
check(any("was read as Terrorism / TRIA and has been moved" in n for n in n1), n1)
check(any("REVIEW REQUIRED" in n and "names Riverbend Management Inc as Named Insured" in n and "Sample Hospitality, LLC does not appear" in n
          for n in n1), f"a quote in another name is flagged: {n1}")
check(all(n in d["warnings"] for n in n1), "notes reach the review screen")
snap = copy.deepcopy(d)
check(aa.run_active_assailant_pass(d, ITEMS) == [] and d == snap, "a second run changes nothing and adds no note")
sr.run_subjectivity_rules(d)
check(d["coverages"]["active_assailant"]["subjectivities"] == f["subjectivities"], "the subjectivity rules leave the three items alone")

# b. the model returns the line itself
d = base()
d["coverages"]["active_assailant"] = dict(copy.deepcopy(AS_TERRORISM), limits=[{"description": "Each Deadly Weapon Event", "limit": "$1,000,000"}])
nb = aa.run_active_assailant_pass(d, ITEMS)
check(d["coverages"]["active_assailant"]["limits"] == f["limits"] and not any("moved" in n or "built" in n for n in nb), "kept, and completed from the quote")

# c. the model left the quote out
d = base()
nc = aa.run_active_assailant_pass(d, ITEMS)
c = d["coverages"].get("active_assailant")
check(c and c["carrier"] == BEAZLEY and c["premium"] == 7650 and c["total_premium"] == 7650 and len(c["forms_endorsements"]) == 8
      and any("was not returned by the extraction" in n for n in nc), f"built from the quote: {nc}")

# d. read twice
d = base()
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
d["coverages"]["active_assailant"] = copy.deepcopy(AS_TERRORISM)
nd = aa.run_active_assailant_pass(d, ITEMS)
check("terrorism" not in d["coverages"] and any("had also been read as Terrorism / TRIA" in n for n in nd), f"the copy is removed: {nd}")

# e. a real terrorism quote in the same upload stays where it is
d = base()
d["coverages"]["terrorism"] = {"carrier": "Lloyd's of London", "premium": 1200, "total_premium": 1260,
                               "limits": [{"description": "Certified Acts of Terrorism", "limit": "$5,000,000"}]}
aa.run_active_assailant_pass(d, ITEMS + [{"filename": "AEGIS Terror Shield Quote.pdf", "text": TERROR}])
check(d["coverages"]["terrorism"]["carrier"] == "Lloyd's of London" and d["coverages"]["active_assailant"]["carrier"] == BEAZLEY,
      "terrorism untouched, active assailant beside it")
d = base()
d["coverages"]["terrorism"] = {"carrier": BEAZLEY, "premium": 1200, "total_premium": 1260,
                               "limits": [{"description": "Certified Acts of Terrorism", "limit": "$5,000,000"}]}
aa.run_active_assailant_pass(d, ITEMS)
check(d["coverages"]["terrorism"]["premium"] == 1200 and d["coverages"]["active_assailant"]["premium"] == 7650,
      "a Beazley terrorism line at another premium is not taken for the quote")

# f. no active assailant file: nothing happens
d = base()
d["coverages"]["terrorism"] = {"carrier": "Lloyd's of London", "premium": 1200, "total_premium": 1260}
snap = copy.deepcopy(d)
check(aa.run_active_assailant_pass(d, [ITEMS[0], {"filename": "AEGIS Terror Shield Quote.pdf", "text": TERROR}]) == [] and d == snap,
      "a terrorism quote alone: untouched")

# g. the client is the quote's named insured, or is named on the quote
d = base("Riverbend Management Inc")
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
check(not any("REVIEW REQUIRED" in n for n in aa.run_active_assailant_pass(d, ITEMS)), "no flag when the names agree")
d = base()
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
named = [ITEMS[0], {"filename": FNAME, "text": QUOTE.replace("Named Insureds (if applicable).", "Named Insureds: Sample Hospitality, LLC")}]
check(not any("REVIEW REQUIRED" in n for n in aa.run_active_assailant_pass(d, named)), "no flag when the client is on the quote")

# The model can take the quote's own Named Insured into the proposal's names (the live run of the
# quote by itself returned client_info.named_insured "WS Management Inc"). That is not the client.
d = base()
d["client_info"]["named_insured"] = "Riverbend Management Inc"
d["named_insureds"] = [{"name": "Riverbend Management Inc"}, {"name": "Sample Hospitality, LLC"}]
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
check(any("REVIEW REQUIRED" in n and "names Riverbend Management Inc as Named Insured" in n
          for n in aa.run_active_assailant_pass(d, ITEMS)), "still flagged when only this quote supplies that name")
d = base()
d["named_insureds"] = [{"name": "Riverbend Management Inc"}]
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
both = [{"filename": "Sample GL Quote.pdf", "text": "COMMERCIAL GENERAL LIABILITY\nNamed Insured: Riverbend Management Inc and Sample Hospitality, LLC"},
        ITEMS[1]]
check(not any("REVIEW REQUIRED" in n for n in aa.run_active_assailant_pass(d, both)),
      "no flag when another quote in the upload carries that name too")

# h. two quote options: Option 1 is the line, the other is named
d = base("Riverbend Management Inc")
no = aa.run_active_assailant_pass(d, [{"filename": FNAME, "text": two}])
check(d["coverages"]["active_assailant"]["premium"] == 7650 and any("Option 2 ($2,000,000 for $11,900)" in n and "shows Option 1" in n for n in no),
      f"the second option is named on the review screen: {no}")

# ── 5. the proposal ────────────────────────────────────────────────────────────────────────
d = base()
d["coverages"]["terrorism"] = copy.deepcopy(AS_TERRORISM)
aa.run_active_assailant_pass(d, ITEMS)
sr.run_subjectivity_rules(d)
b = blocks(d)
ps = paragraphs(b)
check("Active Assailant Coverage" in ps and "Terrorism / TRIA Coverage" not in ps, "an Active Assailant section, no Terrorism section")
i = next(n for n, (k, v) in enumerate(b) if k == "P" and v == "Active Assailant Coverage")
summary = dict((r[0], r[1]) for r in table_after(b, "Coverage Summary", i)[1:])
check(summary.get("Carrier") == BEAZLEY and summary.get("Admitted Status") == "Non-Admitted" and summary.get("AM Best Rating") == "A (Excellent)",
      f"coverage summary: {summary}")
check(summary.get("Policy Form") == "Deadly Weapons Protection Insurance Policy (F00857 042022 ed.)"
      and summary.get("Liability to Insured Persons (Section A)") == "Claims made and reported; retroactive date 23-Dec-2026", "form and trigger rows")
check("Wholesaler" not in summary and not any("Wholesale" in p or "Dana Broker" in p for p in ps), "no wholesaler anywhere")
check(table_after(b, "Coverage Limits", i)[1:] == [["Each Deadly Weapon Event", "$1,000,000"], ["Annual Aggregate", "$1,000,000"]], "limits table")
check(table_after(b, "Deductibles", i)[1:] == [["Each Deadly Weapon Event", "$10,000"]], "deductible table")
ac = table_after(b, "Additional Coverages", i)
check(len(ac) == 11 and ["Medical Expenses", "$25,000 Each Eligible Person"] in ac
      and ["Funeral Expenses", "$250,000 Each Event / $15,000 Each Deceased Person / $1,000,000 Aggregate"] in ac, f"sublimits table: {len(ac)} rows")
ft = table_after(b, "Forms & Endorsements", i)
check(ft[1] == ["F00857 042022 ed.", "Deadly Weapons Protection Insurance Policy"] and len(ft) == 10, f"forms table: {len(ft)} rows")
summ = next(v for k, v in b if k == "T" and v and v[0][:2] == ["Coverage", "Carrier"])
check(["Active Assailant", BEAZLEY, "$7,650.00"] in [r[:3] for r in summ] and not any(r[0].startswith("Terrorism") for r in summ),
      f"Premium Summary names the line: {summ}")
j = next((n for n, (k, v) in enumerate(b) if k == "P" and v == f"Active Assailant — {BEAZLEY}"), None)
check(j is not None and b[j + 3][1] == "☐  Fully completed application form prior to binding.", "its subjectivities print under Active Assailant")
# a policy period the quote leaves open is not printed; one with dates is
# (both wordings came back from the live generator for the same quote, 14 minutes apart)
for open_period in ("From: (TBD) To: (TBD)", "12 months; From: (TBD) To: (TBD)", "12/23/2026 to TBD",
                    "To be determined", "12 months from a date to be advised"):
    d["coverages"]["active_assailant"]["policy_period"] = open_period
    bt = blocks(d)
    it = next(n for n, (k, v) in enumerate(bt) if k == "P" and v == "Active Assailant Coverage")
    rows = table_after(bt, "Coverage Summary", it)
    check("Policy Period" not in [r[0] for r in rows] and not any(open_period in " ".join(r) for r in rows),
          f"an open policy period is left off the Coverage Summary: {open_period!r}")
    check(not any("TBD" in p for p in paragraphs(bt)), f"and prints nowhere else: {open_period!r}")
for dated in ("12 months", "01/01/2027 - 01/01/2028", "23-Dec-2026 to 23-Dec-2027"):
    d["coverages"]["active_assailant"]["policy_period"] = dated
    got = dict((r[0], r[1]) for r in table_after(blocks(d), "Coverage Summary", it)[1:]).get("Policy Period", "")
    check(got.lower() == dated.lower(), f"a stated period prints: {dated!r} -> {got!r}")
d["coverages"]["active_assailant"]["policy_period"] = "12/23/2026 - 12/23/2027"
bt = blocks(d)
check(["Policy Period", "12/23/2026 - 12/23/2027"] in table_after(bt, "Coverage Summary", it), "a dated policy period prints")
d["coverages"]["active_assailant"].pop("policy_period")
# ticked Optional on the review screen: listed as optional, and it keeps its section because it is a quote
d["coverages"]["active_assailant"]["optional"] = True
bo = blocks(d)
opt_i = next(n for n, (k, v) in enumerate(bo) if k == "P" and v == "Recommended Optional Coverages")
check(next(v for k, v in bo[opt_i:] if k == "T")[1] == ["Active Assailant", BEAZLEY, "$7,650.00"]
      and "Active Assailant Coverage" in paragraphs(bo), "optional and quoted: listed with its carrier, section kept")

# ── 6. the prompt and the wiring ───────────────────────────────────────────────────────────
prompt = pe.EXTRACTION_USER_PROMPT
check('"active_assailant": {{' in prompt and prompt.index('"active_assailant": {{') > prompt.index('"terrorism": {{'), "the prompt has the coverage")
check('is coverage_type "active_assailant"' in prompt and "Deadly Weapons Protection" in prompt, "and says what goes in it")
check("terrorism/TRIA/certified acts of terrorism/active assailant" not in prompt, "the rule that sent active assailant policies to terrorism is gone")
check(len(pe.EXTRACTION_USER_PROMPT.format(document_text="x")) > 1000, "the prompt still formats")
src = open(os.path.join(ROOT, "proposal_extractor.py"), encoding="utf-8").read()
check(src.index("from active_assailant import run_active_assailant_pass") < src.index("from coverage_recovery import run_coverage_recovery"),
      "the pass runs before the coverage recovery net")
check(src.index('("active_assailant", "run_active_assailant_pass")') < src.index('("subjectivity_rules", "run_subjectivity_rules")'),
      "and again with the quote detail passes, before the subjectivity rules")

# ── 7. roster ──────────────────────────────────────────────────────────────────────────────
ae = pg.ACCOUNT_EXECUTIVES
check("becca_hanes" not in ae and not any("Becca" in v["name"] for v in ae.values()), "Becca Hanes is off the roster")
check(ae.get("julie_light", {}).get("name") == "Julie Light" and ae["julie_light"]["email"] == "julie.light@hubinternational.com"
      and ae["julie_light"]["role"] == "Account Manager - Hotel Franchise", f"Julie Light is on it: {ae.get('julie_light')}")
html = open(os.path.join(ROOT, "templates", "proposal_web.html"), encoding="utf-8").read()
check('value="julie_light"' in html and "becca" not in html.lower() and "Becca" not in open(os.path.join(ROOT, "proposal_generator.py"), encoding="utf-8").read().replace("Becca Hanes removed", ""),
      "the review screen offers Julie Light and not Becca Hanes")
d = base()
d["service_team"] = {"account_executive": "julie_light"}
team = table_after(blocks(d), "Your Service Team")
row = next((r for r in team if r[1] == "Julie Light"), None)
check(row == ["Account Manager - Hotel Franchise", "Julie Light", "", "julie.light@hubinternational.com"], f"her row prints: {row}")
d["service_team"] = {"account_executive": "becca_hanes"}
check(not any("Becca" in " ".join(r) for r in table_after(blocks(d), "Your Service Team")), "an old selection no longer prints Becca Hanes")

print(f"active_assailant_test: {PASS} checks passed")
