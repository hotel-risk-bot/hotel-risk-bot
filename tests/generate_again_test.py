"""One read, generated more than once (Stefan, Dec 23 2026: "can I generate two times meaning
generate proposal and then keep same read and generate without carrier if needed").

Run from the repo root:  python3 tests/generate_again_test.py
No OpenAI calls. Drives the app's own routes the way the page does: save the screen's data,
generate, go back, tick "remove carrier names", generate again, untick, generate again.

Checked:
  * the same session generates again, with the data and options saved before each run
  * the version without carrier names says so in its file name, so the two downloads are not
    mistaken for each other; the download route serves the latest under its own name
  * turning the option off again gives the first proposal back, word for word
  * the download screen has a way back to the review screen, and the email panel keeps what
    was typed and says when its draft is from an earlier version
"""
import copy
import io
import os
import re
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ.setdefault("OPENAI_API_KEY", "test")

import logging  # noqa: E402
logging.disable(logging.CRITICAL)
import base64  # noqa: E402
import web_app  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        raise AssertionError(msg)
    PASS += 1


def doc_text(b64):
    xml = zipfile.ZipFile(io.BytesIO(base64.b64decode(b64))).read("word/document.xml").decode("utf-8")
    return re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", xml))


DATA = {
    "client_info": {"named_insured": "Sample Hotels LLC", "dba": "Holiday Inn"},
    "locations": [{"number": "1", "name": "Holiday Inn", "address": "1 Main St", "city": "Ocala", "state": "FL", "tiv": 21445000}],
    "coverages": {
        "property": {"carrier": "Starr Surplus Lines Insurance Company", "premium": 54000, "total_premium": 56768.62, "tiv": 21445000,
                     "limits": [{"description": "Policy Limit of Liability", "limit": "$21,445,000"}],
                     "forms_endorsements": [{"form_number": "PR 911", "description": "Starr Surplus Lines Insurance Company Declarations"}]},
        "general_liability": {"carrier": "Southlake Specialty Insurance Company", "premium": 51984, "total_premium": 55229.78,
                              "limits": [{"description": "Each Occurrence", "limit": "$1,000,000"}],
                              "deductibles": [{"description": "General Liability - BIPD", "amount": "$2,500 Per Occurrence"}],
                              "forms_endorsements": [{"form_number": "CG 00 01 04/13", "description": "Commercial General Liability Coverage Form"}]},
    },
    "expiring_premiums": {"property": 63848, "general_liability": 55502},
}

client = web_app.app.test_client()
sid = client.post("/api/session", json={"client_name": "Sample Hotels LLC"}).get_json()["session_id"]


def generate(options=None):
    data = copy.deepcopy(DATA)
    if options is not None:
        data["proposal_options"] = options
    up = client.post(f"/api/update/{sid}", json={"data": data})
    check(up.status_code == 200, f"the screen's data is saved: {up.get_json()}")
    res = client.post(f"/api/generate/{sid}")
    check(res.status_code == 200, f"generated: {res.get_json()}")
    return res.get_json()


# 1. with carrier names
g1 = generate()
t1 = doc_text(g1["docx_base64"])
check(re.fullmatch(r"Proposal_Sample_Hotels_LLC_\d{8}\.docx", g1["filename"]), g1["filename"])
check("Starr" in t1 and "Southlake" in t1, "the first proposal names the carriers")
check(g1["carrier_names"] is None, "no carrier names report when the option is off")

# 2. same read, carrier names left off
g2 = generate({"hide_carrier_names": True, "also_remove": ""})
t2 = doc_text(g2["docx_base64"])
check(re.fullmatch(r"Proposal_Sample_Hotels_LLC_\d{8}_No_Carrier_Names\.docx", g2["filename"]), g2["filename"])
check(g2["filename"] != g1["filename"], "the two versions have different file names")
check("Starr" not in t2 and "Southlake" not in t2, "the second proposal names no carrier")
check(g2["carrier_names"] and g2["carrier_names"]["on"], "the carrier names report comes back")
check("$55,229.78" in t2 and "$56,768.62" in t2, "the premiums are the same read")
dl = client.get(f"/api/download/{sid}")
check(dl.status_code == 200 and "_No_Carrier_Names.docx" in dl.headers.get("Content-Disposition", ""),
      f"the download route serves the latest under its own name: {dl.headers.get('Content-Disposition')}")
session_dir = web_app._get_session(sid)["session_dir"]
check(os.path.exists(os.path.join(session_dir, g1["filename"])) and os.path.exists(os.path.join(session_dir, g2["filename"])),
      "the first version is not overwritten by the second")

# 3. option off again: the first proposal, word for word
g3 = generate({"hide_carrier_names": False, "also_remove": ""})
check(g3["filename"] == g1["filename"], g3["filename"])
check(doc_text(g3["docx_base64"]) == t1, "turning the option off again gives the first proposal back")
check(g3["carrier_names"] is None, "and no report")

# 4. a string from an older page still reads as on / off
check(generate({"hide_carrier_names": "true"})["filename"].endswith("_No_Carrier_Names.docx"), "'true' is on")
check(not generate({"hide_carrier_names": ""})["filename"].endswith("_No_Carrier_Names.docx"), "'' is off")

# 5. the page
page = open(os.path.join(ROOT, "templates", "proposal_web.html")).read()
check('onclick="backToReview()"' in page and "Back to Review &amp; Edit" in page, "the download screen has a Back to Review & Edit button")
check(page.index('onclick="backToReview()"') > page.index('id="panel-download"'), "and it is on the download screen")
back = page[page.index("function backToReview()"):]
back = back[:back.index("\n}\n")]
check("goToStep(2)" in back, "it opens the review screen")
check("startNew" not in back and "location" not in back, "without reloading the page, which would drop the read")
gen = page[page.index("getElementById('btn-generate').addEventListener"):]
gen = gen[:gen.index("// -- Back to Review")]
check(gen.index("/api/update/") < gen.index("/api/generate/"), "Generate saves the screen's data before generating, every time")
check(gen.index("renderEmailQuestions();") < gen.index("noteEmailFromEarlierVersion();"), "an earlier email draft is marked after generating again")
check("Press Regenerate to redraft it for this version" in page, "with what to do about it")
rq = page[page.index("function renderEmailQuestions()"):]
rq = rq[:rq.index("\nfunction collectEmailAnswers")]
check(rq.index("emailExpiringTyped[") < rq.index("box.innerHTML = '';") < rq.index("el.value = emailExpiringTyped["),
      "expiring carriers typed on the email panel are kept when the panel is drawn again")
check("Download this version first" in page, "the screen says to download before generating again")

print(f"generate_again_test: {PASS} checks passed")
