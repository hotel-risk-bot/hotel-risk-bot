"""Every quote that was read reaches the proposal (HOS Management, Dec 19 2026).

Run from the repo root:  python3 tests/extra_quotes_test.py
Self-contained: synthetic coverage data in the shape the extractor returns, no OpenAI calls.

HOS Management had four property quotes and two liquor quotes. The fourth property quote
(Lexington, property_alt_3, $33,760.00) and the second liquor quote (Mount Vernon,
liquor_liability_alt_1, $7,804.24) were read, then left off the Premium Summary and its total
($798,369.96 printed, $41,564.24 short), the Subjectivities page and the Carrier Ratings table;
the Lexington section printed after Liquor as "Property Coverage - Option 4".

  * proposal_generator - Premium Summary rows and total, section order, Subjectivities,
    Carrier Ratings, for extra quotes of any line
  * client_email - the email's lines and total agree with the Premium Summary
  * templates/proposal_web.html, web_app - the review screen names the slots and can add them
  * a proposal without extra quotes is unchanged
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
from docx.oxml.ns import qn  # noqa: E402

import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


def prop(carrier, premium, total, addr, tiv, subj):
    return {"carrier": carrier, "premium": premium, "taxes_fees": round(total - premium, 2),
            "total_premium": total, "tiv": tiv, "address": addr,
            "limits": [{"description": "Building", "limit": f"${tiv:,}"}],
            "deductibles": [{"description": "All Other Perils", "amount": "$25,000"}],
            "additional_coverages": [{"description": "Ordinance or Law", "limit": "$1,000,000"}],
            "forms_endorsements": [{"form_number": "CP 00 10 10 12",
                                    "description": "Building and Personal Property Coverage Form"}],
            "warrants": [{"condition": f"Sprinklers in service ({carrier.split()[0]})", "consequence": "Coverage suspended"}],
            "subjectivities": [subj]}


def liquor(premium, total, subj):
    return {"carrier": "Mount Vernon Fire Insurance Company", "premium": premium,
            "taxes_fees": round(total - premium, 2), "total_premium": total,
            "limits": [{"description": "Each Common Cause", "limit": "$1,000,000"}],
            "forms_endorsements": [], "subjectivities": [subj]}


HOS = {
    "client_name": "HOS Management test",
    "client_info": {"named_insured": "HOS Management LLC", "effective_date": "01/01/2027",
                    "address": "1 Main St", "city": "Brunswick", "state": "GA", "zip": "31520"},
    "named_insureds": ["HOS Management LLC"],
    "locations": [
        {"number": "1", "name": "Hampton Inn & Suites Brunswick", "address": "1 Main St",
         "city": "Brunswick", "state": "GA", "zip": "31520", "tiv": 18825000},
        {"number": "2", "name": "Lighthouse Hotel", "address": "2 Shore Rd",
         "city": "Tybee Island", "state": "GA", "zip": "31328", "tiv": 9000000},
        {"number": "3", "name": "Lexington Hotel", "address": "3 Lake Dr",
         "city": "Lexington", "state": "SC", "zip": "29072", "tiv": 6000000}],
    "coverages": {
        "property": prop("Vantage Risk Specialty Insurance Company", 362492, 379435.68,
                         "1 Main St, Brunswick, GA 31520", 200000000, "Signed Vantage application"),
        "property_alt_1": prop("Vantage Risk Specialty Insurance Company", 89973, 95078.48,
                               "1 Main St, Brunswick, GA 31520", 40000000, "Signed second Vantage application"),
        "property_alt_2": prop("Accredited Specialty Insurance Company", 48052, 53315.05,
                               "2 Shore Rd, Tybee Island, GA 31328", 9000000, "Accredited roof report"),
        "property_alt_3": prop("Lexington Insurance Company", 30000, 33760.00,
                               "3 Lake Dr, Lexington, SC 29072", 6000000, "Lexington wind mitigation form"),
        "general_liability": {
            "carrier": "Berkley Specialty Insurance Company", "premium": 258175, "taxes_fees": 11315,
            "total_premium": 269490,
            "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}],
            "forms_endorsements": [{"form_number": "CG 00 01 04 13",
                                    "description": "Commercial General Liability Coverage Form"}],
            "subjectivities": ["Berkley loss runs"]},
        "liquor_liability": liquor(1001, 1050.75, "Liquor license copy for location one"),
        "liquor_liability_alt_1": liquor(7456, 7804.24, "Liquor license copy for location two"),
    },
    "payment_options": [], "warnings": [], "expiring_premiums": {}, "expiring_details": {},
}


def build(data):
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "p.docx")
        pg.generate_proposal(copy.deepcopy(data), out)
        return docx.Document(out)


def table_rows(t):
    return [[c.text.strip() for c in r.cells] for r in t.rows]


def find_table(doc, first_header, second_header=None):
    for t in doc.tables:
        hdr = [c.text.strip() for c in t.rows[0].cells]
        if hdr and hdr[0] == first_header and (second_header is None or (len(hdr) > 1 and hdr[1] == second_header)):
            return table_rows(t)
    return None


def paragraphs_in_order(doc):
    out = []
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            txt = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip()
            if txt:
                out.append(txt)
    return out


def all_text(doc):
    return "\n".join(paragraphs_in_order(doc)) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells)


# ── helpers ────────────────────────────────────────────────────────────────────────────────
check(pg._alt_parts("property_alt_3") == ("property", 3), "property_alt_3 is the 3rd extra property quote")
check(pg._alt_parts("liquor_liability_alt_1") == ("liquor_liability", 1), "liquor alt parsed")
check(pg._alt_parts("workers_compensation_alt_1") == ("workers_compensation", 1), "wc alt parsed")
check(pg._alt_parts("property") == (None, 0) and pg._alt_parts("umbrella_layer_2") == (None, 0), "not extra quotes")
check(pg._is_property_policy_key("property") and pg._is_property_policy_key("property_alt_4"), "property policy keys")
check(not pg._is_property_policy_key("excess_property") and not pg._is_property_policy_key("liquor_liability_alt_1"),
      "excess property and liquor are not property policy keys")
check(pg._PROPERTY_ALT_KEYS == ("property_alt_1", "property_alt_2", "property_alt_3", "property_alt_4"),
      "property slots cover what the extractor can fill")
check("property_alt_4" in pg.COVERAGE_FORM_REJECT_PREFIXES, "5th property quote filters forms like the others")

names = {"property": "Property", "property_alt_1": "Property (Option 2)", "property_alt_2": "Property (Option 3)",
         "excess_property": "Excess Property (Layer 1)", "general_liability": "General Liability",
         "umbrella": "Umbrella / Excess 1", "umbrella_alt_1": "Umbrella / Excess 2",
         "liquor_liability": "Liquor Liability", "crime": "Crime"}
same = pg._name_every_quote({"property": {"carrier": "A", "premium": 1}, "crime": {"carrier": "B", "premium": 1}}, names)
check(same is names, "nothing missing: the list itself comes back")
covs = copy.deepcopy(HOS["coverages"])
covs["umbrella_alt_4"] = {"carrier": "Kinsale Insurance Company", "premium": 5}
covs["crime_alt_1"] = {"carrier": "", "premium": 250}
covs["epli_alt_1"] = {"carrier": "Coalition Insurance Solutions", "premium": 900}
covs["cyber_alt_2"] = {"carrier": "", "premium": 0}                    # empty slot: no row
covs["package"] = {"carrier": "Some Carrier", "premium": 99999}         # not an extra quote: left alone
got = pg._name_every_quote(covs, names)
keys = list(got.keys())
check(keys.index("property_alt_3") == keys.index("property_alt_2") + 1, "4th property quote follows the 3rd")
check(keys.index("liquor_liability_alt_1") == keys.index("liquor_liability") + 1, "2nd liquor quote follows liquor")
check(keys.index("umbrella_alt_4") == keys.index("umbrella_alt_1") + 1, "extra umbrella quote follows the umbrella rows")
check(keys.index("crime_alt_1") == keys.index("crime") + 1, "2nd crime quote follows crime")
check(got["property_alt_3"] == "Property (Lexington)", got.get("property_alt_3"))
check(got["liquor_liability_alt_1"] == "Liquor Liability (Mount Vernon Fire)", got.get("liquor_liability_alt_1"))
check(got["umbrella_alt_4"] == "Umbrella / Excess 5", got.get("umbrella_alt_4"))
check(got["crime_alt_1"] == "Crime (Option 2)", "unknown carrier falls back to Option N")
check(got["epli_alt_1"].startswith("Epli (") and keys[-1] == "epli_alt_1", "a line the list does not name goes last")
check("cyber_alt_2" not in got, "an empty slot gets no row")
check("package" not in got, "a stray non-quote entry is not added to the account")
check([k for k in keys if k in names] == list(names.keys()), "listed rows keep their order")

# ── the proposal: HOS Management shape ─────────────────────────────────────────────────────
doc = build(HOS)
summary = find_table(doc, "Coverage", "Carrier")
check(summary is not None, "premium summary table found")
labels = [r[0] for r in summary]
check(labels == ["Coverage", "Property", "Property (Vantage Risk Specialty)", "Property (Accredited Specialty)",
                 "Property (Lexington)", "General Liability", "Liquor Liability",
                 "Liquor Liability (Mount Vernon Fire)", "Total"], labels)
by_label = {r[0]: r for r in summary}
check(by_label["Property (Lexington)"][-1] == "$33,760.00", by_label["Property (Lexington)"])
check(by_label["Liquor Liability (Mount Vernon Fire)"][-1] == "$7,804.24", by_label["Liquor Liability (Mount Vernon Fire)"])
check(by_label["Total"][-1] == "$839,934.20", f"total is all seven quotes: {by_label['Total']}")

paras = paragraphs_in_order(doc)
heads = [p for p in paras if re.match(r"^(Property|General Liability|Liquor Liability) Coverage( — .+)?$", p)]
check(heads == ["Property Coverage", "Property Coverage — Vantage Risk Specialty",
                "Property Coverage — Accredited Specialty", "Property Coverage — Lexington",
                "General Liability Coverage", "Liquor Liability Coverage",
                "Liquor Liability Coverage — Mount Vernon Fire"], heads)
check(not any("Option 4" in p or "Option 2" in p for p in paras), "no 'Option N' heading when the carrier is known")

text = all_text(doc)
check("Lexington wind mitigation form" in text, "4th property quote's subjectivity printed")
check("Liquor license copy for location two" in text, "2nd liquor quote's subjectivity printed")
check("Property (Lexington) — Lexington Insurance Company" in text, "subjectivity block headed by line and carrier")
check("Sprinklers in service (Lexington)" in text, "4th property quote prints its warrants like the others")
ratings = find_table(doc, "Carrier", "AM Best Rating")
check(ratings is not None, "carrier ratings table found")
rated = {r[0]: r[-1] for r in ratings[1:]}
check(rated.get("Lexington Insurance Company") == "Property (Lexington)", rated)
check(rated.get("Mount Vernon Fire Insurance Company") == "Liquor Liability, Liquor Liability (Mount Vernon Fire)", rated)

# five property quotes: the extractor's last slot
five = copy.deepcopy(HOS)
five["coverages"]["property_alt_4"] = prop("Kinsale Insurance Company", 10000, 10500.00,
                                           "9 Fifth Ave, Macon, GA 31201", 2000000, "Kinsale signed app")
doc5 = build(five)
s5 = {r[0]: r for r in find_table(doc5, "Coverage", "Carrier")}
check("Property (Kinsale)" in s5 and s5["Total"][-1] == "$850,434.20", f"5th property quote counted: {s5.get('Total')}")
h5 = [p for p in paragraphs_in_order(doc5) if p.startswith("Property Coverage")]
check(h5[:5] == ["Property Coverage", "Property Coverage — Vantage Risk Specialty",
                 "Property Coverage — Accredited Specialty", "Property Coverage — Lexington",
                 "Property Coverage — Kinsale"], h5)

# extra quote without a carrier: still a row, still counted, 'Option N'
nocar = copy.deepcopy(HOS)
nocar["coverages"]["property_alt_3"]["carrier"] = ""
sn = {r[0]: r for r in find_table(build(nocar), "Coverage", "Carrier")}
check("Property (Option 4)" in sn and sn["Total"][-1] == "$839,934.20", list(sn.keys()))

# ── nothing changes when there are no extra quotes ─────────────────────────────────────────
three = copy.deepcopy(HOS)
del three["coverages"]["property_alt_3"]
del three["coverages"]["liquor_liability_alt_1"]
d3 = build(three)
s3 = find_table(d3, "Coverage", "Carrier")
check([r[0] for r in s3] == ["Coverage", "Property", "Property (Vantage Risk Specialty)",
                             "Property (Accredited Specialty)", "General Liability", "Liquor Liability", "Total"],
      [r[0] for r in s3])
check(s3[-1][-1] == "$798,369.96", s3[-1])
check("Lexington" not in all_text(d3) or "Lexington Hotel" in all_text(d3), "no Lexington quote invented")

# the alternates the Premium Summary lists by number keep their rows and their headings
numbered = copy.deepcopy(three)
numbered["coverages"]["umbrella"] = {"carrier": "Kinsale Insurance Company", "premium": 29402, "total_premium": 31554.06,
                                     "limits": [{"description": "Each Occurrence", "limit": "$5,000,000"}],
                                     "forms_endorsements": [], "subjectivities": []}
numbered["coverages"]["umbrella_alt_1"] = dict(numbered["coverages"]["umbrella"],
                                               carrier="Ategrity Specialty Insurance Company", total_premium=40000.0)
numbered["coverages"]["cyber"] = {"carrier": "At-Bay Specialty Insurance Company", "premium": 3000, "total_premium": 3150.0,
                                  "limits": [], "forms_endorsements": [], "subjectivities": []}
numbered["coverages"]["cyber_alt_1"] = dict(numbered["coverages"]["cyber"],
                                            carrier="Coalition Insurance Solutions", total_premium=2900.0)
dn = build(numbered)
ln = [r[0] for r in find_table(dn, "Coverage", "Carrier")]
check("Umbrella / Excess 2" in ln and "Cyber (Option 2)" in ln, ln)
pn = paragraphs_in_order(dn)
check("Umbrella Coverage — Option 2" in pn and "Cyber Coverage — Option 2" in pn,
      [p for p in pn if "Option" in p])

# ── client email agrees with the Premium Summary ───────────────────────────────────────────
import client_email as ce  # noqa: E402

ctx = ce.build_email_context(copy.deepcopy(HOS), {})
elines = [(e["coverage"], e["proposed_premium"]) for e in ctx["coverages"]]
check([c for c, _p in elines] == ["Property", "Property (Vantage Risk Specialty)", "Property (Accredited Specialty)",
                                 "Property (Lexington)", "General Liability", "Liquor Liability",
                                 "Liquor Liability (Mount Vernon Fire)"], elines)
check(("Property (Lexington)", "$33,760.00") in elines, elines)
check(ce._line_rank("property_alt_3") > ce._line_rank("property_alt_2")
      and ce._line_rank("property_alt_3") < ce._line_rank("excess_property"), "email order: 4th property quote with property")
check(ce._line_rank("liquor_liability_alt_1") > ce._line_rank("liquor_liability")
      and ce._line_rank("liquor_liability_alt_1") < ce._line_rank("excess_liquor_liability"), "email order: 2nd liquor with liquor")
check(ce._line_rank("property_alt_1") == ce._LINE_ORDER.index("property_alt_1"), "listed lines keep their rank")
check(ce._line_rank("something_new") == len(ce._LINE_ORDER), "unknown lines still sort last")
check("839,934.20" in repr(ctx["totals"]), f"email total is all seven quotes: {ctx['totals']}")

# ── review screen and API names ────────────────────────────────────────────────────────────
page = open(os.path.join(ROOT, "templates", "proposal_web.html"), encoding="utf-8").read()
for key, label in (("property_alt_3", "Property — Policy 4"), ("property_alt_4", "Property — Policy 5")):
    check(f'<option value="{key}">{label}</option>' in page, f"{key} can be added by hand")
    check(f"{key}: '{label}'" in page, f"{key} named on the review screen")
check("liquor_liability_alt_1: 'Liquor Liability — Policy 2'" in page, "2nd liquor quote named on the review screen")
web = open(os.path.join(ROOT, "web_app.py"), encoding="utf-8").read()
check('"property_alt_3": "Property — Policy 4"' in web and '"liquor_liability_alt_1": "Liquor Liability — Policy 2"' in web,
      "API names for the review screen")

print(f"extra_quotes_test: {PASS} checks passed")
