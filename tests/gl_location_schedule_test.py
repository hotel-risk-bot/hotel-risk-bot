"""The liability quote's own Schedule of Locations decides the Liability ticks (Downtown Ocala LLC, Dec 21 2026).

Run from the repo root:  python3 tests/gl_location_schedule_test.py
Self-contained: text in the layout the quote prints, the SOV rows as sov_parser returns them,
coverage data in the shape the extractor returns. No OpenAI calls.

The account has two hotels on the Starr property quote. The Southlake GL quote schedules one
(120 E Silver Springs Blvd, the Hilton Garden Inn) and carries CG 21 44. The proposal gave the
Holiday Inn Express (Anchor of Ocala LLC, property only) a Liability tick and printed
"Liability Locations 2": the builder's "blanket GL" rule assumes a GL quote with three or more
rating classes covers every property location.

  * gl_premises_audit - reads the quote's Schedule of Locations page; refuses a page it cannot
    read cleanly; stores the list on the GL coverage
  * proposal_generator - Liability ticks and the Liability Locations count follow that list;
    two hotels four numbers apart on one street stay two hotels
  * without a readable schedule nothing changes
  * the page as the live server holds it (Dec 22 2026): a short schedule page is also read by OCR
    and that read is appended, so the page prints twice, the second time with one space after
    the location number. The first version stopped at the repeated heading and the fix never
    took effect on the live generator.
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

import gl_premises_audit as ga  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── the quote's text, as extract_document_smart hands it on ────────────────────────────────
GL_TEXT = """--- Page 1 ---
FUTURISTIC UNDERWRITERS                                   QUOTATION
                                              SOUTHLAKE SPECIALTY INSURANCE COMPANY
INSURED INFORMATION: DOWNTOWN OCALA LLC
                     DBA: Hilton Garden Inn
                     11980 SE 22ND AVENUE ROAD, Ocala, FL, 34480
LOCATIONS:                        See attached for Schedule of Locations

COVERAGE – GENERAL LIABILITY

--- Page 13 ---
POLICY NUMBER:                                     COMMERCIAL GENERAL LIABILITY
                                                              CG DS 01 10 01
                  COMMERCIAL GENERAL LIABILITY DECLARATIONS
ALL PREMISES YOU OWN, RENT OR OCCUPY

See attached for Schedule of Locations

--- Page 17 ---
Schedule of Locations
1   120 E SILVER SPRINGS BLVD, Ocala, FL, 34470




                                                  FUT 1005 04/24

--- Page 18 ---
SCHEDULE OF FORMS
FUT 1005       04/24     Schedule of Locations                                 Interline
CG 21 44       04/17     Designated Premises                                   General Liability
"""

PROPERTY_TEXT = """--- Page 1 ---
PROPERTY QUOTATION
CARRIER: Starr Surplus Lines Insurance Company (Non-Admitted)
DESCRIPTION & LOCATION OF PROPERTY INSURED: Per Schedule on file
vv. Schedule of Locations Endorsement PR 056 (09/14)
"""

rows = ga.parse_location_schedule(GL_TEXT)
check(rows == [{"number": "1", "address": "120 E Silver Springs Blvd", "city": "Ocala", "state": "FL", "zip": "34470"}], rows)
check(ga.schedule_line(rows[0]) == "120 E Silver Springs Blvd, Ocala, FL 34470", ga.schedule_line(rows[0]))
check(ga.parse_location_schedule(PROPERTY_TEXT) == [], "a property quote that only mentions the words has no schedule")
check(ga.parse_location_schedule("") == [] and ga.parse_location_schedule(None) == [], "empty text")

THREE = """--- Page 9 ---
Schedule of Locations
1   1551 BEAR CREEK PIKE, Columbia, TN, 38401
2   1561 Halifax Dr, Columbia, TN 38401-1234
3   4055 Street Rd, Bensalem, PA, 19020
                                                  FUT 1005 04/24
--- Page 40 ---
Schedule of Locations
1   1551 BEAR CREEK PIKE, Columbia, TN, 38401
2   1561 Halifax Dr, Columbia, TN 38401-1234
3   4055 Street Rd, Bensalem, PA, 19020
"""
r3 = ga.parse_location_schedule(THREE)
check([r["address"] for r in r3] == ["1551 Bear Creek Pike", "1561 Halifax Dr", "4055 Street Rd"], r3)
check([r["zip"] for r in r3] == ["38401", "38401", "19020"], "ZIP+4 read as the five-digit ZIP")
check(len(r3) == 3, "the schedule printed again in the specimen policy is not counted twice")

check(ga.parse_location_schedule("--- Page 2 ---\nSchedule of Locations\n1   120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n"
                                 "See additional locations on file with the company\n") == [],
      "a line on the page that is not a location row: the page is not trusted")
check(ga.parse_location_schedule("--- Page 2 ---\nSchedule of Locations\n1   1 Main St, Ocala, FL, 34470\n"
                                 "3   9 Oak Ave, Ocala, FL, 34471\n") == [], "numbers that skip: a row is missing, not trusted")
check(ga.parse_location_schedule("--- Page 2 ---\nSchedule of Locations\n2   9 Oak Ave, Ocala, FL, 34471\n") == [],
      "a schedule that does not start at 1 is not trusted")
check(ga.parse_location_schedule("--- Page 2 ---\nPREMIUM BREAKDOWN\nSchedule of Locations\n1   1 Main St, Ocala, FL, 34470\n") == [],
      "only a page headed Schedule of Locations counts")
check(ga.parse_location_schedule("Schedule of Locations\n1   1 Main St, Ocala, FL, 34470\n")[0]["address"] == "1 Main St",
      "text without page markers still reads")

# ── the page as the live server holds it: its own text, then the OCR read of the same page ──
# Railway log, Dec 22 2026 07:49: "OCR (thin) page 17: merged to 222 chars" and then
# "GL location schedule: unreadable line on the schedule page, not used: 'Schedule of Locations'".
LAYER_17 = "Schedule of Locations\n1   120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n\n\n\n\n" + " " * 50 + "FUT 1005 04/24\n"
OCR_17 = "Schedule of Locations\n1 120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\nFUT 1005 04/24"
LIVE_17 = LAYER_17 + "\n" + OCR_17            # extract_text_from_pdf_smart: _ent["text"] + "\n" + ocr_text
check(len(LIVE_17) == 222, f"the doubled page is the 222 characters the server logged: {len(LIVE_17)}")
check(GL_TEXT.count(LAYER_17.rstrip("\n")) == 1, "the fixture's page 17 is the page's own text")
GL_TEXT_LIVE = GL_TEXT.replace(LAYER_17.rstrip("\n"), LIVE_17)
check(GL_TEXT_LIVE.count("Schedule of Locations\n1") == 2, "page 17 printed twice")
check(ga.parse_location_schedule(GL_TEXT_LIVE) == rows, f"the doubled page reads as one location: {ga.parse_location_schedule(GL_TEXT_LIVE)}")


def page(body):
    return "--- Page 17 ---\n" + body


ONE = "Schedule of Locations\n1   120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n"
check(ga.parse_location_schedule(page(ONE + "Schedule of Locations\n1\t120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n")) == rows,
      "OCR read with a tab after the number")
check(ga.parse_location_schedule(page(ONE + "# Schedule of Locations\n1 120 E. Silver Springs Blvd., Ocala, FL 34470\n")) == rows,
      "OCR read with a marked heading and its own punctuation: the page's own text wins")
check(ga.parse_location_schedule(page(ONE + "**Schedule of Locations**\n1 120 E SILVER SPRNGS BLVD, Ocala, FL, 34470\n")) == rows,
      "a letter OCR misread in a row already read does not cost the page")
check(ga.parse_location_schedule(page(ONE + "Schedule of Locations\nLocation Number   Address\n1\n"
                                           "120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\nFUT 1005 04/24\n")) == rows,
      "OCR read with a column heading and the number on its own line")
check(ga.parse_location_schedule(page(ONE + "Schedule of Locations\n| 1 | 120 E SILVER SPRINGS BLVD, Ocala, FL, 34470 |\n")) == rows,
      "OCR read laid out as a table")
more = ga.parse_location_schedule(page(ONE + "Schedule of Locations\n1 120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n"
                                             "2 3580 SW 38TH AVE, Ocala, FL, 34474\n"))
check([r["address"] for r in more] == ["120 E Silver Springs Blvd", "3580 Sw 38Th Ave"],
      f"a row only the OCR read has (a table printed as a picture) is added: {more}")
check(ga.parse_location_schedule(page(ONE + "Schedule of Locations\n1 120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n"
                                            "3580 SW 38TH AVE, Ocala, FL, 34474\n")) == [],
      "an address in the OCR read that belongs to no row: the page is not trusted")
check(ga.parse_location_schedule(page(ONE + "Schedule of Locations\n1 120 E SILVER SPRINGS BLVD, Ocala, FL, 34470\n"
                                            "3 9 Oak Ave, Ocala, FL, 34471\n")) == [],
      "OCR rows whose numbers skip: not trusted")
check(ga.parse_location_schedule(page(ONE + "See additional locations on file with the company\n")) == [],
      "before any second reading an unknown line still rejects the page")
# a page with no text of its own, read only by OCR
check(ga.parse_location_schedule(page(OCR_17)) == rows, "a page read only by OCR (one space after the number)")
check(ga.parse_location_schedule(page("Schedule of Locations\n1 5th Avenue, New York, NY, 10001\n")) == [],
      "one space and no house number after it: '1' may be the house number, not location 1")
check(ga.parse_location_schedule(page("Schedule of Locations\n120 5th Avenue, New York, NY, 10001\n")) == [],
      "an address with no location number is not a row")
check(ga.parse_location_schedule(page("Schedule of Locations\n1 12B Main St, Ocala, FL 34470\n"))[0]["address"] == "12B Main St",
      "house number with a letter")


def gl_cov(**over):
    cov = {
        "carrier": "Southlake Specialty Insurance Company", "premium": 63204.0, "taxes_fees": 3333.77,
        "total_premium": 66537.77,
        "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"},
                   {"description": "General Aggregate", "limit": "$2,000,000"}],
        "schedule_of_classes": [
            {"location": "Primary", "address": "120 E Silver Springs Blvd, Ocala, FL 34470", "brand_dba": "Hilton Garden Inn",
             "class_code": "45193", "classification": "Hotels and Motels - without pools or beaches - four stories or more",
             "exposure": "5,200,000", "rate": "8.987", "premium": "46,731"},
            {"location": "Primary", "address": "120 E Silver Springs Blvd, Ocala, FL 34470", "brand_dba": "Hilton Garden Inn",
             "class_code": "16916", "classification": "Restaurants - with sales of alcoholic beverages that are 30% or more",
             "exposure": "1,250,000", "rate": "10.988", "premium": "13,735"},
            {"location": "Primary", "address": "120 E Silver Springs Blvd, Ocala, FL 34470", "brand_dba": "Hilton Garden Inn",
             "class_code": "16916", "classification": "Restaurants - with sales of alcoholic beverages that are 30% or more",
             "exposure": "1,250,000", "rate": "0.621", "premium": "776"},
            {"location": "Primary", "address": "120 E Silver Springs Blvd, Ocala, FL 34470", "brand_dba": "Hilton Garden Inn",
             "class_code": "58177", "classification": "Hotels/Motels", "exposure": "450,000", "rate": "13.5466",
             "premium": "6,096"},
        ],
        "designated_premises": ["120 E Silver Springs Blvd, Ocala, FL 34470"],
        "forms_endorsements": [{"form_number": "CG 21 44 04/17", "description": "Designated Premises"},
                               {"form_number": "FUT 1005 04/24", "description": "Schedule of Locations"}],
        "subjectivities": [],
    }
    cov.update(over)
    return cov


# ── the audit stores the list on the GL coverage ───────────────────────────────────────────
ITEMS = [{"filename": "Starr Ground Up x Flood Quote - To Agent 4.pdf", "text": PROPERTY_TEXT},
         {"filename": "Downwtown Ocala Quote V2.pdf", "text": GL_TEXT}]
data = {"coverages": {"general_liability": gl_cov(designated_premises=[]),
                      "property": {"carrier": "Starr Surplus Lines Insurance Company", "premium": 79949}}}
notes = ga.run_gl_premises_audit(data, ITEMS)
g = data["coverages"]["general_liability"]
check(len(notes) == 1 and notes[0]["locations"] == 1 and notes[0]["source_file"] == "Downwtown Ocala Quote V2.pdf", notes)
check(g["premises_schedule"] == rows and g["premises_schedule_source"] == "Downwtown Ocala Quote V2.pdf", g.get("premises_schedule"))
check(g["designated_premises"] == ["120 E Silver Springs Blvd, Ocala, FL 34470"], "empty premises list filled from the schedule")
check("premises_schedule" not in data["coverages"]["property"], "property coverage untouched")

kept = {"coverages": {"general_liability": gl_cov(designated_premises=["120 E Silver Springs Blvd, Ocala, FL 34470"])}}
ga.run_gl_premises_audit(kept, ITEMS)
check(kept["coverages"]["general_liability"]["designated_premises"] == ["120 E Silver Springs Blvd, Ocala, FL 34470"],
      "a premises list that is already complete is kept as extracted")

no_carrier = {"coverages": {"general_liability": gl_cov(carrier="")}}
check(ga.run_gl_premises_audit(no_carrier, ITEMS) == [] and "premises_schedule" not in no_carrier["coverages"]["general_liability"],
      "no carrier, no audit")
other_carrier = {"coverages": {"general_liability": gl_cov(carrier="Berkley Specialty Insurance Company")}}
check(ga.run_gl_premises_audit(other_carrier, ITEMS) == [], "a schedule in another carrier's file is not this coverage's")
points_past = gl_cov()
points_past["schedule_of_classes"][1]["location"] = "Location #3"
pp = {"coverages": {"general_liability": points_past}}
check(ga.run_gl_premises_audit(pp, ITEMS) == [] and "premises_schedule" not in points_past,
      "classes point at location 3, schedule lists 1: the list is incomplete, not used")
check(ga.run_gl_premises_audit({"coverages": {"general_liability": gl_cov()}}, [ITEMS[0]]) == [], "no GL file, nothing stored")
check(ga.run_gl_premises_audit({}, ITEMS) == [] and ga.run_gl_premises_audit(None, None) == [], "empty data")

# ── the proposal ───────────────────────────────────────────────────────────────────────────
SOV = {"source": "test", "summary": {}, "totals": {"tiv": 32295000.0}, "locations": [
    {"client_name": "MGM Hotels", "corporate_name": "Downtown Ocala LLC", "dba": "Hilton Garden Inn",
     "hotel_flag": "Hilton Garden Inn", "location_num": 1, "building_num": 1,
     "address": "120 East Silver Springs Boulevard", "city": "Ocala", "state": "FL", "zip_code": "34470",
     "occupancy": "Hotel", "building_value": 16000000.0, "contents_value": 1850000.0, "bi_value": 1575000.0,
     "tiv": 19425000.0, "num_rooms": 107},
    {"client_name": "MGM Hotels", "corporate_name": "Anchor of Ocala LLC", "dba": "Holiday Inn Express",
     "hotel_flag": "Holiday Inn Express", "location_num": 3, "building_num": 1,
     "address": "3580 Southwest 38th Avenue", "city": "Ocala", "state": "FL", "zip_code": "34474",
     "occupancy": "Hotel", "building_value": 9500000.0, "contents_value": 1500000.0, "bi_value": 1750000.0,
     "tiv": 12870000.0, "num_rooms": 76},
]}


def ocala(gl):
    return {
        "client_name": "Downtown Ocala LLC",
        "client_info": {"named_insured": "Downtown Ocala LLC", "dba": "Hilton Garden Inn",
                        "address": "120 E Silver Springs Blvd, Ocala, FL 34470", "effective_date": "01/01/2027"},
        "named_insureds": [{"name": "Downtown Ocala LLC", "dba": "Hilton Garden Inn"},
                           {"name": "Anchor of Ocala LLC", "dba": "Holiday Inn Express"}],
        "locations": [
            {"number": "1", "name": "Hilton Garden Inn", "corporate_entity": "Downtown Ocala LLC",
             "address": "120 East Silver Springs Boulevard", "city": "Ocala", "state": "FL", "zip": "34470", "tiv": 19425000},
            {"number": "2", "name": "Holiday Inn Express", "corporate_entity": "Anchor of Ocala LLC",
             "address": "3580 Southwest 38th Avenue", "city": "Ocala", "state": "FL", "zip": "34474", "tiv": 12870000}],
        "sov_data": copy.deepcopy(SOV),
        "coverages": {
            "property": {"carrier": "Starr Surplus Lines Insurance Company", "premium": 79949.0, "taxes_fees": 6076.86,
                         "total_premium": 86025.86, "tiv": 32295000,
                         "limits": [{"description": "Policy Limit of Liability", "limit": "$32,295,000"}],
                         "forms_endorsements": [{"form_number": "PR 001 D (05-12)", "description": "Property Coverage Declarations Form"}],
                         "subjectivities": []},
            "general_liability": gl,
        },
        "payment_options": [], "warnings": [], "expiring_premiums": {}, "expiring_details": {},
    }


def build(data):
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "p.docx")
        pg.generate_proposal(copy.deepcopy(data), out)
        return docx.Document(out)


def table(doc, *header):
    for t in doc.tables:
        hdr = [c.text.strip() for c in t.rows[0].cells]
        if hdr[:len(header)] == list(header):
            return [[c.text.strip() for c in r.cells] for r in t.rows]
    return None


def info(doc):
    return {r[0]: r[1] for r in (table(doc, "Item", "Details") or [])}


TICK, DASH = "\u2713", "\u2014"

# the live behaviour, kept when the quote's schedule was not read: both hotels ticked
old = build(ocala(gl_cov()))
sl = table(old, "#", "Property Name")
check(sl is not None and [r[1] for r in sl[1:3]] == ["Hilton Garden Inn", "Holiday Inn Express"], sl)
check([r[-1] for r in sl[1:3]] == [TICK, TICK], f"without the schedule the count rules stand: {sl[1:3]}")
check(info(old).get("Liability Locations") == "2", info(old))

# with the quote's own schedule on the coverage
with_sched = gl_cov()
d2 = {"coverages": {"general_liability": with_sched}}
ga.run_gl_premises_audit(d2, ITEMS)
check(with_sched.get("premises_schedule") == rows, "audit result on the coverage")
new = build(ocala(with_sched))
sl = table(new, "#", "Property Name")
hilton, hie = sl[1], sl[2]
check(hilton[1] == "Hilton Garden Inn" and hilton[-2:] == [TICK, TICK], f"Hilton Garden Inn: property and liability: {hilton}")
check(hie[1] == "Holiday Inn Express" and hie[-2:] == [TICK, DASH], f"Holiday Inn Express: property only: {hie}")
check(len(sl) == 4 and sl[3][1] == "Total", f"two hotels and a total row, nothing added: {sl}")
i2 = info(new)
check(i2.get("Total Number of Locations") == "2" and i2.get("Property Locations") == "2", i2)
check(i2.get("Liability Locations") == "1", f"Liability Locations follows the schedule: {i2}")
ni = table(new, "#", "Named Insured")
check(ni is not None and [r[1] for r in ni[1:]] == ["Downtown Ocala LLC DBA Hilton Garden Inn",
                                                    "Anchor of Ocala LLC DBA Holiday Inn Express"],
      f"the owner of the property-only hotel stays a named insured: {ni}")

# the same through the doubled page the live server holds
live_cov = gl_cov()
d_live = {"coverages": {"general_liability": live_cov}}
ga.run_gl_premises_audit(d_live, [dict(it, text=GL_TEXT_LIVE) if it.get("text") == GL_TEXT else it for it in ITEMS])
check(any(it.get("text") == GL_TEXT for it in ITEMS), "the GL file is among the uploaded items")
check(live_cov.get("premises_schedule") == rows, f"live text: list stored on the coverage: {live_cov.get('premises_schedule')}")
sl_live = table(build(ocala(live_cov)), "#", "Property Name")
check([r[-1] for r in sl_live[1:3]] == [TICK, DASH], f"live text: Holiday Inn Express has no Liability tick: {sl_live[1:3]}")
live_note = ga.locations_review_note(ocala(live_cov))
check(live_note and "Holiday Inn Express" in live_note, f"live text: review note names the hotel: {live_note}")

# both hotels on the schedule: both ticked, count 2
both = gl_cov()
both["premises_schedule"] = rows + [{"number": "2", "address": "3580 Sw 38Th Ave", "city": "Ocala", "state": "FL", "zip": "34474"}]
both["designated_premises"] = [ga.schedule_line(r) for r in both["premises_schedule"]]
b = build(ocala(both))
sb = table(b, "#", "Property Name")
check([r[-1] for r in sb[1:3]] == [TICK, TICK] and info(b).get("Liability Locations") == "2", sb)

# two hotels four house numbers apart on one street: only the scheduled one is ticked
near = ocala(gl_cov())
near["sov_data"]["locations"][0].update({"address": "1551 Bear Creek Pike", "city": "Columbia", "state": "TN", "zip_code": "38401",
                                         "dba": "Comfort Suites", "hotel_flag": "Comfort Suites"})
near["sov_data"]["locations"][1].update({"address": "1547 Bear Creek Pike", "city": "Columbia", "state": "TN", "zip_code": "38401",
                                         "dba": "Building LRO", "hotel_flag": "Building LRO"})
near["locations"][0].update({"address": "1551 Bear Creek Pike", "city": "Columbia", "state": "TN", "name": "Comfort Suites"})
near["locations"][1].update({"address": "1547 Bear Creek Pike", "city": "Columbia", "state": "TN", "name": "Building LRO"})
ng = near["coverages"]["general_liability"]
for e in ng["schedule_of_classes"]:
    e["address"] = "1551 Bear Creek Pike, Columbia, TN 38401"
ng["designated_premises"] = ["1551 Bear Creek Pike, Columbia, TN 38401"]
ng["premises_schedule"] = [{"number": "1", "address": "1551 Bear Creek Pike", "city": "Columbia", "state": "TN", "zip": "38401"}]
sn = table(build(near), "#", "Property Name")
got = {r[2]: r[-1] for r in sn[1:3]}
check(got == {"1551 Bear Creek Pike": TICK, "1547 Bear Creek Pike": DASH}, f"neighbouring addresses: {sn[1:3]}")
check(pg._same_premises("1551 BEAR CREEK PIKE", "1551 BEAR CREEK PK") or pg._same_premises("1551 BEAR CREEK PIKE", "1551 BEAR CREEK PIKE"),
      "same number, same street")
check(not pg._same_premises("1547 BEAR CREEK PIKE", "1551 BEAR CREEK PIKE"), "different house numbers are different premises")
check(pg._same_premises("120 E SILVER SPRINGS BLVD", pg._normalize_addr("120 East Silver Springs Boulevard")), "spelled-out street matches")

# junk in the field is ignored
check(pg._gl_premises_schedule({"premises_schedule": "1 Main St"}) == [] and pg._gl_premises_schedule(None) == []
      and pg._gl_premises_schedule({"premises_schedule": [None, {"address": ""}, {"address": "1 Main St"}]}) == [{"address": "1 Main St"}],
      "only rows with an address count")

# ── wiring ─────────────────────────────────────────────────────────────────────────────────
src = open(os.path.join(ROOT, "proposal_extractor.py"), encoding="utf-8").read()
check("from gl_premises_audit import run_gl_premises_audit" in src, "extractor runs the audit")
check(src.index("run_gl_premises_audit(") > src.index("run_auto_schedule_audit("), "after the other schedule checks")
_hook = src.index("run_gl_premises_audit(")
check("from premium_reconcile import run_premium_pass" in src[_hook:], "before the premium pass")

# ── review-screen note ─────────────────────────────────────────────────────────────────────
nd = ocala(with_sched)
note = ga.locations_review_note(nd)
check(note is not None and note in nd["warnings"], "note added to the review screen")
check("lists 1 location (120 E Silver Springs Blvd, Ocala, FL 34470)" in note, note)
check("Holiday Inn Express (3580 Southwest 38th Avenue, Ocala)" in note and "Hilton Garden Inn" not in note, note)
check(note.startswith("Locations check — liability: the Southlake Specialty Insurance Company quote"), note)
ga.locations_review_note(nd)
check(sum(1 for w in nd["warnings"] if str(w).startswith("Locations check — liability:")) == 1, "not added twice")
check(ga.locations_review_note(ocala(both)) is None, "every hotel on the schedule: no note")
check(ga.locations_review_note(ocala(gl_cov())) is None, "no schedule read: no note")
check(ga.locations_review_note({}) is None and ga.locations_review_note(None) is None, "empty data")
web = open(os.path.join(ROOT, "web_app.py"), encoding="utf-8").read()
check("from gl_premises_audit import locations_review_note" in web
      and web.index("locations_review_note(merged_data)") < web.index('session["extracted_data"] = merged_data'),
      "web app writes the note once the location list is final")

print(f"gl_location_schedule_test: {PASS} checks passed")
