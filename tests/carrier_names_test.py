"""The "remove carrier names" option (Stefan, Dec 22 2026: "add option to remove carrier names
including names mentioned in the forms lists").

Run from the repo root:  python3 tests/carrier_names_test.py
Self-contained: synthetic proposal data in the shape the extractor returns, no OpenAI calls.

  * carrier_names - which names are found, where each kind may be taken out, what replaces them
  * proposal_generator - Carrier rows and columns left off, second quotes named "Option N",
    forms lists / subjectivities / payment terms without names, locations and insureds untouched
  * the option is off unless ticked, and a proposal built without it prints exactly as before
  * client_email - the email names no carrier when the option is on
  * templates/proposal_web.html, web_app - the tick is on the review screen and saved with the data
"""
import copy
import os
import re
import sys
import tempfile
import threading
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
from docx.oxml.ns import qn  # noqa: E402
from docx.table import Table  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

import carrier_names as cn  # noqa: E402
import client_email as ce  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


def names(carriers, extras=(), account=""):
    return cn.Names(carriers=list(carriers), extras=list(extras), account=account)


# ── 1. the option ────────────────────────────────────────────────────────────────────────────
check(not cn.is_on({}), "off when the data carries no options")
check(not cn.is_on({"proposal_options": {"hide_carrier_names": False}}), "off when unticked")
check(cn.is_on({"proposal_options": {"hide_carrier_names": True}}), "on when ticked")
check(not cn.is_on({"proposal_options": "yes"}) and not cn.is_on(None), "a malformed option is off")
check(cn.extra_names({"proposal_options": {"also_remove": " UmbrellaPro, Great Point ;\nab, umbrellapro "}})
      == ["UmbrellaPro", "Great Point"], "extra names: split, trimmed, short ones and repeats dropped")
check(not cn.active(), "nothing is withheld outside a build")
with cn.withheld({"proposal_options": {"hide_carrier_names": True}}) as _on:
    check(_on and cn.active(), "withheld inside the block")
    with cn.withheld({}):
        check(not cn.active(), "an inner build without the option is not withheld")
    check(cn.active(), "and the outer one is restored")
check(not cn.active(), "reset after the block")

# ── 2. which names ───────────────────────────────────────────────────────────────────────────
DATA = {
    "client_name": "Sample Hospitality LLC",
    "client_info": {"named_insured": "Sample Hospitality LLC", "dba": "Lakeview Inn"},
    "locations": [{"name": "Lakeview Inn", "address": "3 Lake Dr", "city": "Lexington", "state": "SC"}],
    "coverages": {
        "property": {"carrier": "Lexington Insurance Company (Non-Admitted)"},
        "general_liability": {"carrier": "SCOTTSDALE INSURANCE COMPANY"},
        "umbrella": {"carrier": "StarStone Specialty Insurance Company",
                     "underlying_insurance": [{"carrier": "The Burlington Insurance Company", "coverage": "GL"},
                                              {"carrier": "General Liability", "coverage": "GL"},
                                              {"carrier": "TBD", "coverage": "Auto"}, "a bare string row"],
                     "tower_structure": [{"layer": "Primary", "carrier": "StarStone Specialty Insurance Company"}]},
        "crime": {"carrier": "National Casualty Company"},
        "note": "not a coverage",
    },
    "payment_options": [{"carrier": "Commission", "terms": "x"}, {"carrier": "Scottsdale Insurance Company"}],
}
found = cn.carriers_named(DATA)
check(found == ["Lexington Insurance Company", "SCOTTSDALE INSURANCE COMPANY", "StarStone Specialty Insurance Company",
                "The Burlington Insurance Company", "National Casualty Company", "Scottsdale Insurance Company"][:5],
      f"carriers read from the coverages, underlying, tower and payment terms, once each: {found}")
check("General Liability" not in found and "TBD" not in found and "Commission" not in found,
      "a line of coverage or a placeholder in a carrier field is not a name")
N = cn.Names(DATA)
check(sorted(x.lower() for x in N.short) == ["burlington", "scottsdale", "starstone"],
      f"short names taken out on their own: {N.short}")
kept = {k["name"]: k["why"] for k in N.kept}
check("location or insured name" in kept.get("Lexington", ""), "Lexington is a city on this account: its short name stays")
check(kept.get("National") == "an ordinary word", "National is an ordinary word: its short name stays")

hb = {"coverages": {"property": {"carrier": "Certain Underwriters at Lloyd's, London",
                                 "hotelbound": {"detected": True, "lead_insurer": "Canopius US Insurance, Inc.",
                                                "shared_limits": {}}}}}
found_hb = cn.carriers_named(hb)
check("Navigators Specialty Insurance Company" in found_hb and "Canopius US Insurance, Inc." in found_hb,
      "HotelBound: the lead insurer and the aggregate layer insurer are names too")

# ── 3. company names: everywhere, any letter case, the usual abbreviations ───────────────────
T, P = True, False
for text, title, want in (
    ("Scottsdale Insurance Company", T, ""),
    ("SCOTTSDALE INS CO", T, ""),
    ("StarStone Spec Ins Co", T, ""),
    ("Star Stone Specialty Insurance Co. Privacy Notice", T, "Privacy Notice"),
    ("StarStone National Insurance Company", T, ""),                      # a sister company
    ("Service of Suit - StarStone Specialty Insurance Company", T, "Service of Suit"),
    ("The Burlington Insurance Company Privacy Notice", T, "Privacy Notice"),
    ("Notice of the Burlington Insurance Company", T, "Notice of the carrier"),
    ("Scottsdale Insurance Company — General Liability", P, "General Liability"),
    ("General Liability — Scottsdale Insurance Company", P, "General Liability"),
    ("Lexington Insurance Company wind mitigation form", P, "Carrier wind mitigation form"),
    ("National Casualty Company", T, ""),
    ("NATIONAL CASUALTY CO", T, ""),
):
    got = cn.scrub(text, N, title=title)
    check(got == want, f"company name: {text!r} -> {got!r} (want {want!r})")

# ── 4. short names: in quote text, with a capital, and what replaces them ────────────────────
for text, title, want in (
    ("StarStone Cover Page", T, "Cover Page"),
    ("Notice (StarStone)", T, "Notice"),
    ("Exclusion - StarStone Cyber", T, "Exclusion - Cyber"),
    ("Signed StarStone application", P, "Signed carrier application"),
    ("StarStone application answers: the quote is based on the answers below.", P,
     "Carrier application answers: the quote is based on the answers below."),
    ("Completed Scottsdale supplemental application required by Scottsdale prior to binding.", P,
     "Completed carrier supplemental application required by the carrier prior to binding."),
    ("Scottsdale's standard application", P, "The carrier's standard application"),
    ("Sprinklers in service (Burlington)", P, "Sprinklers in service"),
    ("☐  Burlington loss runs", P, "☐  Carrier loss runs"),
    ("- StarStone kept the umbrella.", P, "- The carrier kept the umbrella."),
    ("Issued by StarStone Specialty Insurance, Inc. Coverage applies.", P, "Issued by the carrier. Coverage applies."),
):
    got = cn.scrub(text, N, title=title)
    check(got == want, f"short name: {text!r} -> {got!r} (want {want!r})")

for text in ("3 Lake Dr, Lexington, SC 29072",                  # the hotel's city
             "Lexington wind mitigation form",                   # reported, not guessed at
             "national casualty company", "a national account",  # the ordinary words
             "Employers Liability", "General Liability",
             "Exclusion of Other Acts of Terrorism Committed Outside the United States",
             "Kinsale Insurance Company"):                       # not a carrier on this account
    check(cn.scrub(text, N, title=True) == text and cn.scrub(text, N) == text, f"left alone: {text!r}")
check(cn.scrub("StarStone Cover Page", N, title=True, short=False) == "StarStone Cover Page",
      "short=False (locations, insureds): a short name on its own is not touched")
check(cn.scrub("the starstone hotel", N) == "the starstone hotel", "a short name is only matched with a capital")

# names that begin with an ordinary word go only as the whole company name
O = names(["Great American Insurance Company", "Federal Insurance Company", "Liberty Mutual", "Travelers",
           "Property and Casualty Insurance Company of Hartford", "United States Fire Insurance Company",
           "Mount Vernon Fire Insurance Company", "General Star Indemnity Company",
           "Beazley Excess and Surplus Insurance, Inc.", "Starr Surplus Lines Insurance Company"])
for text, title, want in (
    ("Great American Insurance Group Privacy Notice", T, "Privacy Notice"),
    ("Great American tradition", P, "Great American tradition"),
    ("Federal Insurance Company", T, ""),
    ("Federal Insurance Office", P, "Federal Insurance Office"),
    ("Liberty Mutual", T, ""),
    ("Liberty of contract", P, "Liberty of contract"),
    ("We are a property and casualty insurance company broker", P, "We are a property and casualty insurance company broker"),
    ("Property and Casualty Insurance Company of Hartford", T, ""),
    ("Losses outside the United States", P, "Losses outside the United States"),
    ("United States Fire Insurance Company", T, ""),
    ("Travelers Checks Coverage", T, "Travelers Checks Coverage"),
    ("Travelers application", P, "Carrier application"),
    ("Signed Mount Vernon application", P, "Signed carrier application"),
    ("General Star application", P, "Carrier application"),
    ("Beazley Excess Liability Form", T, "Excess Liability Form"),          # "Excess" is the form's word
    ("Beazley Deadly Weapons Protection Policy F00857 042022 ed.", T, "Deadly Weapons Protection Policy F00857 042022 ed."),
    ("Starr Property Coverage Form", T, "Property Coverage Form"),
    ("Starr Surplus Lines", T, ""),
    ("per Starr underwriting guidelines, approved by Starr.", P, "per carrier underwriting guidelines, approved by the carrier."),
):
    got = cn.scrub(text, O, title=title)
    check(got == want, f"ordinary-word names: {text!r} -> {got!r} (want {want!r})")

L = names(["Certain Underwriters at Lloyd's, London"])
check(cn.scrub("A (Excellent) XV — Lloyd's; all participating program insurers rated A- or better", L, title=True)
      == "A (Excellent) XV; all participating program insurers rated A- or better", "Lloyd's in a rating line")
check(cn.scrub("Certain Underwriters at Lloyd's, London", L, title=True) == "", "Lloyd's, the full form")

# typed names
X = names(["Scottsdale Insurance Company"], extras=["UmbrellaPro", "Great Point"])
check(cn.scrub("☐  You must log in to UmbrellaPro, complete all subject-to items.", X)
      == "☐  You must log in to the carrier, complete all subject-to items.", "a typed name, in a sentence")
check(cn.scrub("Coverage must be completed in umbrellapro on or before 12/23/2026", X)
      == "Coverage must be completed in the carrier on or before 12/23/2026", "a typed name in any letter case")
check(cn.scrub("Great Point Program Notice", X, title=True) == "Program Notice", "a typed name, in a title")
check(cn.scrub("3 Lake Dr, Lexington, SC", names(["Scottsdale Insurance Company"], extras=["Lexington"]), title=True, short=False)
      == "3 Lake Dr, Lexington, SC", "a typed name is taken out of quote text only, never out of a location")
check(not names([]), "no names, nothing to do")
check(cn.scrub("StarStone Cover Page", names([])) == "StarStone Cover Page", "no names: text unchanged")


# ── 5. the proposal ──────────────────────────────────────────────────────────────────────────
def proposal_data():
    forms_gl = [{"form_number": "CG 00 01 04 13", "description": "Commercial General Liability Coverage Form"},
                {"form_number": "UTS-9g", "description": "Scottsdale Insurance Company Service of Suit Clause"},
                {"form_number": "GLS-289s", "description": "Human Trafficking Exclusion"}]
    forms_umb = [{"form_number": "", "description": d} for d in (
        "Following Form Excess Liability Insurance Policy", "StarStone Cover Page",
        "Sexual Abuse & Human Trafficking Exclusion", "Service of Suit - StarStone Specialty Insurance Company")]
    return {
        "client_name": "Sample Hospitality LLC",
        "client_info": {"named_insured": "Sample Hospitality LLC", "dba": "Lakeview Inn",
                        "address": "3 Lake Dr, Lexington, SC 29072", "effective_date": "01/01/2027"},
        "named_insureds": ["Sample Hospitality LLC"],
        "locations": [{"number": "1", "name": "Lakeview Inn", "address": "3 Lake Dr", "city": "Lexington",
                       "state": "SC", "zip": "29072", "tiv": 9000000}],
        "coverages": {
            "property": {"carrier": "Lexington Insurance Company", "carrier_admitted": False,
                         "premium": 30000, "total_premium": 33760, "tiv": 9000000,
                         "address": "3 Lake Dr, Lexington, SC 29072",
                         "limits": [{"description": "Building", "limit": "$9,000,000"}],
                         "deductibles": [{"description": "All Other Perils", "amount": "$25,000"}],
                         "forms_endorsements": [{"form_number": "CP 00 10 10 12",
                                                 "description": "Building and Personal Property Coverage Form"},
                                                {"form_number": "LX 01", "description": "Lexington Insurance Company"}],
                         "warrants": [{"condition": "Sprinklers in service (Lexington Insurance Company)",
                                       "consequence": "Coverage suspended"}],
                         "subjectivities": ["Lexington wind mitigation form", "Signed Lexington Insurance Company application"]},
            "property_alt_1": {"carrier": "Vantage Risk Specialty Insurance Company", "carrier_admitted": False,
                               "premium": 31000, "total_premium": 34000, "tiv": 9000000,
                               "limits": [{"description": "Building", "limit": "$9,000,000"}],
                               "forms_endorsements": [{"form_number": "VR 100", "description": "Vantage Risk Policy Jacket"}],
                               "subjectivities": ["Signed Vantage application"]},
            "general_liability": {"carrier": "Scottsdale Insurance Company", "carrier_admitted": False,
                                  "premium": 20000, "total_premium": 21000,
                                  "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}],
                                  "forms_endorsements": forms_gl,
                                  "subjectivities": ["Signed and dated TRIA form due at binding.",
                                                     "Completed Scottsdale supplemental application required by Scottsdale prior to binding.",
                                                     "Scottsdale Insurance Company"]},
            "umbrella": {"carrier": "StarStone Specialty Insurance Company", "carrier_admitted": False,
                         "premium": 8000, "total_premium": 9000,
                         "limits": [{"description": "Each Occurrence", "limit": "$10,000,000"}],
                         "underlying_insurance": [
                             {"carrier": "Employers Compensation Insurance Company", "coverage": "Employers Liability",
                              "limits": "$1,000,000"},
                             {"carrier": "The Burlington Insurance Company", "coverage": "General Liability",
                              "limits": "$1,000,000 / $2,000,000"},
                             "Burlington - Liquor Liability $1,000,000"],
                         "tower_structure": [{"layer": "Primary", "carrier": "StarStone Specialty Insurance Company",
                                              "limits": "$10,000,000 xs Primary"}],
                         "forms_endorsements": forms_umb,
                         "subjectivities": ["In order to bind coverage, you must log in to UmbrellaPro and complete all items."]},
            "active_assailant": {"carrier": "Beazley Excess and Surplus Insurance, Inc.", "carrier_admitted": False,
                                 "premium": 7650, "total_premium": 7650, "optional": True,
                                 "policy_form": "Beazley Deadly Weapons Protection Policy F00857 042022 ed.",
                                 "limits": [{"description": "Each Deadly Weapon Event", "limit": "$1,000,000"}],
                                 "forms_endorsements": [{"form_number": "F00857 042022 ed.",
                                                         "description": "Deadly Weapons Protection Policy"}]},
        },
        "payment_options": [
            {"carrier": "StarStone Specialty Insurance Company", "coverage_type": "Umbrella / Excess",
             "terms": "Premium is due to StarStone within twenty (20) days of inception.", "mep": "25%"},
            {"carrier": "Scottsdale Insurance Company", "coverage_type": "",
             "terms": "Minimum and Advance Premium: 100%", "mep": "25%"}],
        "expiring_premiums": {"property": 30000, "general_liability": 22000, "umbrella": 8000},
    }


def build(data):
    data = copy.deepcopy(data)
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "p.docx")
        pg.generate_proposal(data, out)
        return docx.Document(out), data


def lines(doc):
    out = []
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            t = Paragraph(el, doc).text.strip()
            if t:
                out.append(t)
        elif el.tag == qn("w:tbl"):
            for r in Table(el, doc).rows:
                out.append(" | ".join(tc.text.strip() for tc in [docx.table._Cell(x, None) for x in r._tr.findall(qn("w:tc"))]))
    return out


def table_after(doc, heading, header0=None):
    """The first table after the heading paragraph (optionally with the given first header cell)."""
    seen = False
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p") and Paragraph(el, doc).text.strip() == heading:
            seen = True
        elif el.tag == qn("w:tbl") and seen:
            t = Table(el, doc)
            if header0 is None or t.rows[0].cells[0].text.strip() == header0:
                return t
    return None


def header(t):
    return [c.text.strip().replace("\n", " ") for c in t.rows[0].cells]


base = proposal_data()
doc_off, data_off = build(base)
off = lines(doc_off)
check("carrier_names_report" not in data_off, "option off: no report")
check(any("Scottsdale Insurance Company" in ln for ln in off) and any(ln == "StarStone Cover Page" or "StarStone Cover Page" in ln for ln in off),
      "option off: the proposal names its carriers, as before")
unticked = copy.deepcopy(base)
unticked["proposal_options"] = {"hide_carrier_names": False, "also_remove": "Lakeview"}
check(lines(build(unticked)[0]) == off, "unticked (even with names typed): the proposal prints exactly as without the option")

on_data = copy.deepcopy(base)
on_data["proposal_options"] = {"hide_carrier_names": True, "also_remove": "UmbrellaPro"}
doc_on, data_on = build(on_data)
on = lines(doc_on)
text_on = "\n".join(on)
rep = data_on.get("carrier_names_report") or {}

# no carrier named anywhere
for name in ("Scottsdale", "StarStone", "Star Stone", "Beazley", "Burlington", "Vantage", "Employers Compensation",
             "Lexington Insurance", "UmbrellaPro", "Ins Co"):
    check(not re.search(rf"\b{re.escape(name)}\b", text_on, re.I), f"option on: {name!r} is nowhere on the proposal")
check(rep.get("on") is True and rep.get("missed") == [], f"report: nothing the patterns know is left ({rep.get('missed')})")
check(rep.get("changed", 0) >= 10, f"report: counts the places changed ({rep.get('changed')})")
check(any(n.startswith("Scottsdale") for n in rep.get("names") or []) and "UmbrellaPro" in (rep.get("names") or []),
      "report: lists the names it worked from")

# the account's own Lexington stays; the bare short name is reported, not guessed at
check(sum(1 for ln in on if "Lexington" in ln) >= 2 and any("3 Lake Dr | Lexington | SC" in ln for ln in on),
      "option on: the hotel's address in Lexington, SC is untouched")
check(any(ln == "☐  Lexington wind mitigation form" for ln in on), "the bare short name that is also the hotel's city stays")
check(any(k["name"] == "Lexington" and k["count"] >= 1 and "location or insured name" in k["why"] for k in rep.get("kept") or []),
      f"and is reported for a look before sending ({rep.get('kept')})")
check(any(ln == "☐  Signed carrier application" for ln in on), "its company name is still taken out of the subjectivities")

# Premium Summary
ps = table_after(doc_on, "Coverage Premium Comparison")
check(header(ps) == ["Coverage", "Expiring Premium", "Proposed Premium", "$ Change", "% Change"], f"Premium Summary columns: {header(ps)}")
ps_off = table_after(doc_off, "Coverage Premium Comparison")
check(header(ps_off)[1] == "Carrier" and len(ps_off.rows) == len(ps.rows), "same rows as with the option off")
for r_on, r_off in zip(ps.rows, ps_off.rows):
    a = [tc.text for tc in [docx.table._Cell(x, None) for x in r_on._tr.findall(qn("w:tc"))]]
    b = [tc.text for tc in [docx.table._Cell(x, None) for x in r_off._tr.findall(qn("w:tc"))]]
    check(len(a) == 5 and len(b) == 6, "one cell fewer in every row")
    if b[0].startswith("Property ("):
        check(a[0] == "Property (Option 2)" and b[0].startswith("Property (Vantage"), f"second property quote: {a[0]!r} (was {b[0]!r})")
        check(a[1:] == b[2:], "its figures are unchanged")
    else:
        check(a == [b[0]] + b[2:], f"row {b[0]!r}: same figures, no carrier")


def widths(t):
    return [[int(tc.find(qn("w:tcPr")).find(qn("w:tcW")).get(qn("w:w"))) for tc in r._tr.findall(qn("w:tc"))] for r in t.rows]


check(all(sum(a) == sum(b) for a, b in zip(widths(ps), widths(ps_off))), "the table keeps its full width")
check(len(ps._tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol"))) == 5, "and its grid has five columns")
total = ps.rows[-1]
check(total.cells[0].text == "Total" and total.cells[2].text == ps_off.rows[-1].cells[3].text, "Total row and its figure are intact")
opt = table_after(doc_on, "Recommended Optional Coverages")
check(header(opt) == ["Coverage", "Premium Indication"] and [c.text for c in opt.rows[1].cells] == ["Active Assailant", "$7,650.00"],
      "Recommended Optional Coverages: line and indication only")

# Payment Options, Subjectivities
pay = table_after(doc_on, "Payment Options")
check(header(pay) == ["Policy Type", "Payment Terms", "Min. Earned Premium"], f"Payment Options header: {header(pay)}")
check([r.cells[0].text for r in pay.rows[1:]] == ["Umbrella / Excess", "General Liability"],
      "payment terms are named by policy type; a row without one takes the line its carrier writes")
check(pay.rows[1].cells[1].text == "Premium is due to the carrier within twenty (20) days of inception.", "a name inside the terms")
for want in ("Property", "Property (Option 2)", "General Liability", "Umbrella / Excess 1"):
    check(want in on, f"subjectivities are headed {want!r}")
check("☐  Completed carrier supplemental application required by the carrier prior to binding." in on, "a name inside a subjectivity")
check("☐  In order to bind coverage, you must log in to the carrier and complete all items." in on, "a typed name inside a subjectivity")
i_gl = on.index("General Liability")
check(on[i_gl + 1].startswith("☐") and on[i_gl + 2].startswith("☐") and not on[i_gl + 3].startswith("☐"),
      "a subjectivity that was nothing but the carrier's name is dropped")

# coverage sections
check("Property Coverage — Option 2" in on and not any("Coverage — Vantage" in ln for ln in on), "second property section is 'Option 2'")
cs = table_after(doc_on, "Coverage Summary")
rows_cs = [c.cells[0].text for c in cs.rows]
check("Carrier" not in rows_cs and rows_cs[1:3] == ["Admitted Status", "AM Best Rating"], f"Coverage Summary: {rows_cs}")
check(any(ln == "Policy Form | Deadly Weapons Protection Policy F00857 042022 ed." for ln in on), "policy form row without the name")
und = table_after(doc_on, "Underlying Insurance")
check(header(und) == ["Coverage", "Limits"], f"Underlying Insurance columns: {header(und)}")
check([[c.text for c in r.cells] for r in und.rows[1:]] == [["Employers Liability", "$1,000,000"],
                                                             ["General Liability", "$1,000,000 / $2,000,000"],
                                                             ["Liquor Liability $1,000,000", ""]],
      "underlying rows keep coverage and limits; a row that came as one string keeps its text without the name")
tw = table_after(doc_on, "Umbrella Tower Structure")
check(header(tw) == ["Layer", "Limits"] and [c.text for c in tw.rows[1].cells] == ["Primary", "$10,000,000 xs Primary"], "tower: layer and limits")

# forms lists
for want in ("UTS-9g | Service of Suit Clause", " | Cover Page", " | Service of Suit", "VR 100 | Policy Jacket", "LX 01 | Carrier form"):
    check(want in on, f"forms list row {want!r}")
check("CG 00 01 04 13 | Commercial General Liability Coverage Form" in on and "GLS-289s | Human Trafficking Exclusion" in on,
      "form numbers and the other rows are as printed")
check("Sprinklers in service | Coverage suspended" in on, "a name in a warrant")

# Carrier Ratings
cr = table_after(doc_on, "Carrier Ratings Summary")
check(header(cr) == ["Coverages", "AM Best Rating", "Admitted Status"] and len(cr.rows) == len(table_after(doc_off, "Carrier Ratings Summary").rows),
      f"Carrier Ratings: by line of coverage ({header(cr)})")

# nothing else moved: every other line of the proposal is the same
_named = re.compile(r"Carrier|Scottsdale|StarStone|Beazley|Burlington|Vantage|Lexington Insurance|Employers Compensation"
                    r"|UmbrellaPro|Ins Co|^Coverage Summary$|^Item \| Details$|^Total \|")
_untouched = [ln for ln in off if not _named.search(ln)]
check(len(_untouched) > 200 and all(ln in set(on) for ln in _untouched),
      f"every line that named no carrier prints the same ({len(_untouched)} lines)")
for must in ("Named Insureds", "1 | Sample Hospitality LLC", "Schedule of Locations", "Information Summary"):
    check(any(must in ln for ln in on), f"still there: {must!r}")

# a typed name that is also the hotel's name: gone from the quote text, never from the account's pages
typed = copy.deepcopy(on_data)
typed["proposal_options"]["also_remove"] = "UmbrellaPro, Lexington"
typed_lines = lines(build(typed)[0])
check("☐  Carrier wind mitigation form" in typed_lines, "a typed name goes from the subjectivities")
check(any("3 Lake Dr | Lexington | SC" in ln for ln in typed_lines)
      and any("3 Lake Dr, Lexington, SC 29072" in ln for ln in typed_lines), "and stays in the address on the cover and the schedule of locations")

# the data is not changed by the build (the rules that read carrier names still see them)
check(data_on["coverages"]["umbrella"]["carrier"] == "StarStone Specialty Insurance Company"
      and data_on["coverages"]["umbrella"]["forms_endorsements"][1]["description"] == "StarStone Cover Page"
      and data_on["payment_options"][0]["carrier"] == "StarStone Specialty Insurance Company",
      "the proposal data keeps its carrier names")
check(lines(build(base)[0]) == off, "a build without the option right after one with it prints the carriers again")

# two proposals at once, one with the option and one without
results = {}


def _run(tag, d):
    results[tag] = lines(build(d)[0])


threads = [threading.Thread(target=_run, args=("on", on_data)), threading.Thread(target=_run, args=("off", base)),
           threading.Thread(target=_run, args=("on2", on_data)), threading.Thread(target=_run, args=("off2", base))]
for t in threads:
    t.start()
for t in threads:
    t.join()
check(results["on"] == on and results["on2"] == on and results["off"] == off and results["off2"] == off,
      "builds running side by side do not share the option")

# a HotelBound placement: the insurers on the disclosure page and the Lloyd's rating line
hb_data = copy.deepcopy(base)
hb_data["coverages"] = {"property": dict(base["coverages"]["property"], carrier="Certain Underwriters at Lloyd's, London",
                                         am_best_rating="A (Excellent) XV — Lloyd's; all participating program insurers rated A- or better",
                                         hotelbound={"detected": True, "program_limit": 400000000, "tiv": 9000000,
                                                     "shared_limits": {}})}
hb_data["proposal_options"] = {"hide_carrier_names": True}
hb_text = "\n".join(lines(build(hb_data)[0]))
check("Navigators" not in hb_text and "Lloyd" not in hb_text, "HotelBound: neither Lloyd's nor the aggregate layer insurer is named")
check("account insured by the carrier and administered by McLarens" in hb_text, "and the disclosure sentence still reads")
check("AM Best Rating | A (Excellent) XV; all participating program insurers rated A- or better" in hb_text, "the rating line keeps its rating")

# drop_table_column on its own
d0 = docx.Document()
t0 = pg.create_styled_table(d0, ["A", "B", "C"], [["1", "2", "3"]], col_widths=[1.0, 2.0, 3.0])
cn.drop_table_column(t0, 1)
check([c.text for c in t0.rows[1].cells] == ["1", "3"] and widths(t0) == [[4320, 4320], [4320, 4320]],
      "drop_table_column: the column goes and its width joins the first one")
cn.drop_table_column(t0, 5)
check(len(t0.rows[0].cells) == 2, "drop_table_column: a column that is not there is ignored")

# ── 6. the client email ──────────────────────────────────────────────────────────────────────
answers = {"contact_first_name": "Sam", "expiring_carriers": {"general_liability": "Burlington"}}
ctx_off = ce.build_email_context(copy.deepcopy(base), answers)
check(not ctx_off.get("carrier_names_withheld") and ctx_off["coverages"][0]["carrier"] == "Lexington",
      "email, option off: carriers named as before")
check("proposed carrier Scottsdale" in ce._context_to_prompt(ctx_off) and "WITHHELD" not in ce._context_to_prompt(ctx_off),
      "email, option off: the facts name the carriers")
with cn.withheld(on_data):
    ctx_on = ce.build_email_context(copy.deepcopy(on_data), answers)
check(ctx_on.get("carrier_names_withheld") is True, "email, option on: flagged")
check(all(c["carrier"] == "" and c["expiring_carrier"] == "" for c in ctx_on["coverages"] + ctx_on["optional_coverages"]),
      "email, option on: no proposed or expiring carrier in the facts")
check([c["coverage"] for c in ctx_on["coverages"]][:2] == ["Property", "Property (Option 2)"], "email: the second property quote is 'Option 2'")
prompt = ce._context_to_prompt(ctx_on)
check("CARRIER NAMES ARE WITHHELD" in prompt and "proposed carrier" not in prompt.split("Coverages, ALREADY")[1],
      "email, option on: the model is told, and given no name")
for name in ("Scottsdale", "StarStone", "Beazley", "Burlington", "Vantage"):
    check(name not in prompt, f"email, option on: {name!r} is not in the facts")
body = ("Hi Sam,\n\nAttached, is the finalized proposal for Lakeview Inn.\n\n"
        "Proposed carriers are Scottsdale for General Liability and StarStone Specialty for Umbrella/Excess.\n\n"
        "The key points are:\n- General Liability has a $5,000 deductible with Scottsdale.\n"
        "- Umbrella/Excess excludes Sexual Abuse & Human Trafficking.\n\nStefan")
clean = ce.withhold_carriers(body, ctx_on)
check("Proposed carriers" not in clean and "Scottsdale" not in clean and "StarStone" not in clean, "email: the carriers sentence and any name are gone")
check(clean.split("\n")[:5] == ["Hi Sam,", "", "Attached, is the finalized proposal for Lakeview Inn.", "", "The key points are:"],
      "email: no gap is left where the sentence stood")
check("- General Liability has a $5,000 deductible with the carrier." in clean
      and "- Umbrella/Excess excludes Sexual Abuse & Human Trafficking." in clean, "email: the rest reads as written")
check(ce.withhold_carriers("Lakeview Inn in Lexington renews.", ctx_on) == "Lakeview Inn in Lexington renews.",
      "email: the hotel's own city is not touched")

# ── 7. review screen and API ─────────────────────────────────────────────────────────────────
page = open(os.path.join(ROOT, "templates", "proposal_web.html"), encoding="utf-8").read()
for needle in ('id="opt-hide-carriers"', 'id="opt-hide-extra"', "hide_carrier_names: _hc2.checked", "renderCarrierNamesNote(genData.carrier_names)",
               "_hc.checked = !!_po.hide_carrier_names"):
    check(needle in page, f"review screen: {needle}")
check(page.index('id="proposal-options-card"') < page.index('id="btn-generate"'), "the option sits just above Generate")
check('id="opt-hide-carriers" onchange' in page and "checked" not in page.split('id="opt-hide-carriers"')[1].split(">")[0],
      "the tick is off until the user ticks it")
web = open(os.path.join(ROOT, "web_app.py"), encoding="utf-8").read()
check('"carrier_names": _names_report' in web and "with carrier_names.withheld(data):" in web,
      "API: Generate returns what the option did; the email is drafted under the same option")

print(f"carrier_names_test: {PASS} checks passed")
