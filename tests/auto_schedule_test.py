"""Regression checks for the commercial auto schedule and the hotel count (Murphco, Dec 15 2026).

Run from the repo root:  python3 tests/auto_schedule_test.py
Self-contained: synthetic text in the layout the extractor produces, no OpenAI calls.

  * auto_schedule_audit - every vehicle and rated driver on the quote, no dates of birth kept
  * proposal_extractor._trim_page_margins - each page's left margin trimmed before the budget is shared
  * proposal_generator - Rated Drivers table; two hotels side by side are two hotels
"""
import os
import sys
import tempfile
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
if "openai" not in sys.modules:
    try:
        import openai  # noqa: F401
    except Exception:
        _m = types.ModuleType("openai")
        _m.OpenAI = object
        sys.modules["openai"] = _m

import docx  # noqa: E402

import auto_schedule_audit as au  # noqa: E402
import proposal_extractor as pe  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        print(f"FAIL: {msg}")
        sys.exit(1)
    PASS += 1


PAD = " " * 60
DOTS = PAD + "." * 90
QUOTE = f"""--- Page 3 ---
{PAD}Sample Hotels Inc.
{PAD}Page 3 of 6
{PAD}Rated drivers
{PAD}The insured declares that no persons other than those listed in this application are expected to operate, even occasionally,
{PAD}the vehicle(s) described in this application.
{PAD}                              Date
{PAD}                              of                         Additional
{PAD}Name                          Birth      Points         information
{DOTS}
{PAD}Alex W Sample                 03/29/1946 0
{DOTS}
{PAD}ALEX  C SAMPLE                07/19/1984 0
{DOTS}
{PAD}MARIA   E DE LA CRUZ          04/13/1950 3
{DOTS}
{PAD}PAT O'NEIL-SMITH              05/02/1968 9
{PAD}Drive Other Car - Broad Form
{PAD}Schedule of listed individuals
{PAD}     First Name          Last Name             Relationship
{PAD}1.   Alex                Sample                Shareholder in LLC (C)
{PAD}Outline of coverage
{PAD}Bodily Injury and Property Damage Liability      $1,000,000 combined single limit
--- Page 4 ---
Auto coverage schedule
{PAD}1.   2014 TOYOTA 4RUNNER Actual Cash Value (plus $2,000.00 Permanently Attached Equip)
{PAD}     VIN: JTEBU5JR6E5163166 Garaging Zip Code: 32073 Radius: 50 miles Annual Mileage: 8,000 - 11,999
{PAD}     Personal use: Y Body type: Sport Utility Vehicle
{PAD}     Premium   $4267   $1300   $84   $27
{PAD}2.   2014 MERCEDES-BENZ SL Actual Cash Value (plus $2,000.00 Permanently Attached Equip)
{PAD}     VIN: WDDJK7DA2EF021503 Garaging Zip Code: 32073 Radius: 50 miles Annual Mileage: 4,000 - 7,999
--- Page 6 ---
{PAD}6.   2026 FORD TRANSIT Actual Cash Value (plus $2,000.00 Permanently Attached Equip)
{PAD}     VIN: 1FBVU4XG3TKA87670 Garaging Zip Code: 32073 Radius: 50 miles Annual Mileage: 8,000 - 11,999
{PAD}Premium discounts
{PAD}2014 TOYOTA 4RUNNER      Anti-Lock Brakes, Airbag and Anti-Theft Device Standard
"""

# --- parsing ---------------------------------------------------------------------------------
veh = au.parse_vehicle_schedule(QUOTE)
check([v["vin"] for v in veh] == ["JTEBU5JR6E5163166", "WDDJK7DA2EF021503", "1FBVU4XG3TKA87670"], veh)
check((veh[1]["year"], veh[1]["make"], veh[1]["model"]) == ("2014", "Mercedes-Benz", "SL"), veh[1])
check((veh[2]["make"], veh[2]["model"], veh[2]["garage_location"]) == ("Ford", "TRANSIT", "32073"), veh[2])
drv = au.parse_rated_drivers(QUOTE)
check([d["name"] for d in drv] == ["Alex W Sample", "Alex C Sample", "Maria E De La Cruz", "Pat O'Neil-Smith"], drv)
check(len(drv) == 4 and [d["points"] for d in drv] == ["0", "0", "3", "9"], drv)
check(all("date" not in k and "dob" not in k and "birth" not in k for d in drv for k in d), "no date of birth is kept")
check(not any("1946" in str(v) or "1984" in str(v) for d in drv for v in d.values()), "no birth year in a value")
check(au.parse_rated_drivers("Rated drivers\nNone listed\nOutline of coverage\n") == [], "an empty table")
check(au.parse_vehicle_schedule("Policy number ABCDEFGH123456789 applies") == [], "a 17-character token is not a vehicle")
check(au.parse_vehicle_schedule("  1   2019 FORD TRANSIT   1FTBW3XG5KKA12345   Orlando") != [], "a one-line schedule row")
GL = "Exclusions and Endorsements:\nCAS3173-1220 - Exclusion - Human Trafficking\nCG0001-0413 - Commercial General Liability Coverage Form\n"
check(au.parse_vehicle_schedule(GL) == [] and au.parse_rated_drivers(GL) == [], "a GL quote has neither")

# --- the audit fills in what the first read missed ----------------------------------------------
cov = {"carrier": "Progressive Express Ins Company", "premium": 36181,
       "vehicle_schedule": [{"year": "2014", "make": "Toyota", "model": "4Runner", "vin": "JTEBU5JR6E5163166"}],
       "drivers": [{"name": "ALEX W SAMPLE", "points": "0", "date_of_birth": "03/29/1946"}]}
gl = {"carrier": "Kinsale Insurance Company", "premium": 48540}
data = {"coverages": {"commercial_auto": cov, "general_liability": gl}, "warnings": []}
notes = au.run_auto_schedule_audit(data, [{"filename": "Kinsale GL.pdf", "text": GL},
                                          {"filename": "Progressive Quote.pdf", "text": QUOTE}])
a = cov["auto_schedule_audit"]
check(a["source_file"] == "Progressive Quote.pdf" and a["quote_vehicles"] == 3 and a["quote_drivers"] == 4, a)
check(a["vehicles_added"] == 2 and a["drivers_added"] == 3, a)
check([v["vin"][-6:] for v in cov["vehicle_schedule"]] == ["163166", "021503", "A87670"], "quote order")
check(cov["vehicle_schedule"][0]["model"] == "4Runner", "an extracted row keeps its own wording")
check(cov["vehicle_schedule"][0].get("garage_location") == "32073", "and gains the garaging zip")
check(len(cov["drivers"]) == 4 and cov["drivers"][0]["name"] == "ALEX W SAMPLE", cov["drivers"])
check("date_of_birth" not in cov["drivers"][0], "an extracted date of birth is removed")
check("vehicle_schedule" not in gl and "drivers" not in gl, "the GL section is untouched")
check(len(notes) == 1 and "added 2 vehicles and 3 drivers" in notes[0] and data["warnings"] == notes, notes)
again = au.run_auto_schedule_audit(data, [{"filename": "Progressive Quote.pdf", "text": QUOTE}])
check(again == [] and len(cov["vehicle_schedule"]) == 3 and len(cov["drivers"]) == 4, "a second run adds nothing")
none = {"coverages": {"commercial_auto": {"carrier": "Progressive", "premium": 1}}}
check(au.run_auto_schedule_audit(none, [{"filename": "Kinsale GL.pdf", "text": GL}]) == []
      and "vehicle_schedule" not in none["coverages"]["commercial_auto"], "no auto quote text, nothing invented")

# --- page margins ------------------------------------------------------------------------------
tr = pe._trim_page_margins(QUOTE)
check(len(tr) < len(QUOTE) * 0.7, f"margins trimmed: {len(QUOTE)} -> {len(tr)}")
check("\nRated drivers\n" in tr and "\nAuto coverage schedule\n" in tr and "--- Page 4 ---" in tr, "lines start at the margin")
_row = [ln for ln in tr.split("\n") if ln.startswith("Name ")][0]
_val = [ln for ln in tr.split("\n") if ln.startswith("Alex W Sample")][0]
check(_row.index("Birth") == _val.index("03/29/1946") - 0 or abs(_row.index("Birth") - _val.index("03/29/1946")) <= 1,
      "columns still line up after the trim")
check(pe._trim_page_margins("Exclusion - Assault or Battery          CG 21 01 04 13")
      == "Exclusion - Assault or Battery          CG 21 01 04 13", "spacing inside a line is untouched")
check(au.parse_vehicle_schedule(tr) == veh and au.parse_rated_drivers(tr) == drv, "the trimmed text parses the same")
check(pe._trim_page_margins("") == "" and pe._trim_page_margins(None) is None, "empty input")
mixed = "--- Page 1 ---\nHeading at the margin\n" + "\n".join("        row %d   value" % k for k in range(20))
check(pe._trim_page_margins(mixed).split("\n")[2] == "row 0   value" and "Heading at the margin" in pe._trim_page_margins(mixed),
      "one flush-left line does not cancel the trim")

# --- generator ---------------------------------------------------------------------------------


def _sov_loc(n, dba, addr, city, occ="Hotel", bldg=1):
    return {"location_num": n, "building_num": bldg, "dba": dba, "address": addr, "city": city, "state": "FL",
            "occupancy": occ, "hotel_flag": dba if occ == "Hotel" else "-", "building_value": 1000000, "tiv": 1500000}


def _types(locs):
    d = {"client_info": {"named_insured": "Sample Hotels Inc."}, "locations": [dict(x) for x in locs],
         "sov_data": {"locations": locs},
         "coverages": {"property": {"carrier": "Starr Surplus Lines Insurance Company", "premium": 1, "total_premium": 1},
                       "commercial_auto": dict(cov)}}
    with tempfile.TemporaryDirectory() as td:
        out = os.path.join(td, "t.docx")
        pg.generate_proposal(d, out)
        doc = docx.Document(out)
    row = [r.cells[1].text for t in doc.tables for r in t.rows if r.cells[0].text.startswith("Location Type")]
    return (row[0] if row else ""), doc


side_by_side = [_sov_loc(1, "Holiday Inn Hotel & Suites", "2725 Graves Road", "Tallahassee"),
                _sov_loc(2, "Hampton Inn", "8210 Hidden River Parkway", "Tampa"),
                _sov_loc(3, "Best Western", "2727 Graves Road", "Tallahassee"),
                _sov_loc(5, "Corporate Office", "360 Corporate Way", "Orange Park", occ="Office")]
lt, doc = _types(side_by_side)
check(lt == "3 Hotel(s), 1 Office(s)", f"two hotels side by side are two hotels: {lt!r}")
lt2, _ = _types([_sov_loc(1, "Hampton Inn", "100 Main Street", "Ocala"), _sov_loc(1, "Hampton Inn", "102 Main Street", "Ocala", bldg=2),
                 _sov_loc(2, "Best Western", "500 Pine Avenue", "Ocala")])
check(lt2 == "2 Hotel(s)", f"two buildings of one numbered location are one hotel: {lt2!r}")
lt3, _ = _types([dict(_sov_loc("", "Hampton Inn", "100 Main Street", "Ocala")), dict(_sov_loc("", "Hampton Inn", "102 Main Street", "Ocala", bldg=2)),
                 dict(_sov_loc("", "Best Western", "104 Main Street", "Ocala"))])
check(lt3 == "2 Hotel(s)", f"no location numbers: same name merges, another name does not: {lt3!r}")

tables = {tuple(c.text for c in t.rows[0].cells): t for t in doc.tables}
vt = tables.get(("Year", "Make", "Model", "VIN", "Garage Location"))
check(vt is not None and len(vt.rows) == 4, "vehicle schedule lists all three vehicles")
dt = tables.get(("#", "Driver", "Points"))
check(dt is not None and len(dt.rows) == 5, "rated drivers table lists all four drivers")
check([c.text for c in dt.rows[4].cells][2] == "9", [c.text for c in dt.rows[4].cells])
full = "\n".join(p.text for p in doc.paragraphs) + "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
check("Rated Drivers" in full and "1946" not in full and "03/29" not in full, "heading printed, no date of birth anywhere")

print(f"auto_schedule_test: {PASS} checks passed")
