"""Client email builder review (Stefan, Dec 22 2026: "do complete review on this AI builder also
keep in mind format for copy paste is important to keep it clean looking").

Run from the repo root:  python3 tests/client_email_review_test.py
No OpenAI calls: the model is replaced by a fake that returns the draft Stefan saw for a
Hampton Inn (general liability, a StarStone umbrella, an Active Assailant policy, a second GL
quote and a second excess quote held as options).

What that draft showed, and what is checked here:
  * "Absolute Firearm(S)"                       -> a plural marker is not a capital
  * "Umbrella/Excess excludes ... Sublimits"    -> says what is excluded
  * his highlight "The umbrella excludes assault & battery ..." never reached the email
                                                -> an exclusion he states joins that line's bullet
  * "I recommend General Liability (Option 2) ... and the 2nd Excess Layer"
                                                -> another quote of a proposed line is an
                                                   alternative with its premium compared, not a
                                                   recommended coverage
  * "$62,812.00"                                -> whole dollars print without cents
  * a highlight bullet that mentions an exclusion could be removed with the exclusion lists
  * the sublimit sentence was never written when the sublimit sat in the Coverage Limits table
  * the body is clean text for pasting into Outlook whatever the model returns
"""
import copy
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("OPENAI_API_KEY", "test")

import logging  # noqa: E402
logging.disable(logging.CRITICAL)
import client_email as ce  # noqa: E402
import proposal_generator as pg  # noqa: E402

PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        raise AssertionError(msg)
    PASS += 1


class _FakeClient:
    reply = ""
    last_messages = None

    def __init__(self, **kw):
        self.chat = types.SimpleNamespace(completions=types.SimpleNamespace(create=self._create))

    def _create(self, **kw):
        _FakeClient.last_messages = kw["messages"]
        return types.SimpleNamespace(choices=[types.SimpleNamespace(
            message=types.SimpleNamespace(content=_FakeClient.reply))])


import openai  # noqa: E402
openai.OpenAI = _FakeClient

GL_FORMS = [{"form_number": n, "description": d} for n, d in (
    ("CG 40 15 (12-20)", "Cannabis Exclusion with Hemp Exception"),
    ("CG 21 47 (12-07)", "Employment-Related Practices Exclusion"),
    ("UTS-650 (12-24)", "Absolute Firearm(S) Exclusion"),
    ("UTS-180g (07-23)", "Communicable Disease Exclusion"),
    ("UTS-571 (11-20)", "Exclusion - Human Trafficking"),
    ("CG 00 01 (04-13)", "Commercial General Liability Coverage Form"))]
UMB_FORMS = [{"form_number": "", "description": d} for d in (
    "Following Form Excess Liability Insurance Policy", "Communicable Disease Exclusion",
    "Employment Related Practices Exclusion",
    "Total Pollution Exclusion with a Building Heating, Cooling and Dehumidifying Equipment Exception and a Hostile Fire Exception",
    "No Coverage for Sublimits", "Sexual Abuse & Human Trafficking Exclusion")]
DATA = {
    "client_info": {"named_insured": "Sample Hospitality, LLC", "dba": "Hampton Inn"},
    "locations": [{"address": "1 Main St", "city": "Anytown", "state": "CA"}],
    "coverages": {
        "general_liability": {"carrier": "Scottsdale Insurance Company", "total_premium": 44696.70,
                              "limits": [{"description": "General Aggregate", "limit": "$2,000,000"},
                                         {"description": "Per Occurrence", "limit": "$1,000,000"}],
                              "deductibles": [{"description": "Bodily Injury, Property Damage", "amount": "$5,000 per Occurrence"}],
                              "forms_endorsements": GL_FORMS},
        "general_liability_alt_1": {"carrier": "", "total_premium": 62812, "optional": True},
        "umbrella": {"carrier": "StarStone Specialty Insurance Company", "total_premium": 7104.07,
                     "limits": [{"description": "Per Occurrence", "limit": "$10,000,000"}],
                     "forms_endorsements": UMB_FORMS},
        "umbrella_layer_2": {"carrier": "", "total_premium": 29890, "optional": True},
        "active_assailant": {"carrier": "Beazley Excess and Surplus Insurance, Inc.", "total_premium": 7650,
                             "limits": [{"description": "Each Deadly Weapon Event", "limit": "$1,000,000"}],
                             "deductibles": [{"description": "Each Deadly Weapon Event", "amount": "$10,000"}]},
        "cyber": {"carrier": "At-Bay Specialty Insurance Company", "total_premium": 3476.42, "optional": True},
    },
    "expiring_premiums": {"general_liability": 44312, "umbrella": 4139},
}
HIGHLIGHTS = ("policy excludes firearms but we included optional active assailant policy to pick up the exposure. "
              "Human trafficking is still excluded like the expiring policy. The umbrella excludes assault & battery, "
              "abuse  and human trafficking.  I have an option to include these coverage but it's a lot more premium.  "
              "Liability would be $62,812 and the umbrella $29,890")
ANSWERS = {"highlights": HIGHLIGHTS, "expiring_carriers": {"general_liability": "Burlington", "umbrella": "StarStone"}}

# The draft Stefan saw (4:10 pm), with one bullet reworded the way the model also writes it
SEEN = """SUBJECT: Hampton Inn Renewal Proposal
BODY:
Attached, is the finalized proposal for Hampton Inn with a $10,999.77 increase, or 22.7%.

Proposed carriers are Scottsdale for General Liability, StarStone Specialty for Umbrella/Excess, and Beazley Excess and Surplus for Active Assailant.

The key points are:
- General Liability has a $5,000 per-occurrence deductible. Human trafficking remains excluded, as it was under the expiring policy.
- General Liability policy excludes Cannabis (with Hemp exception), Employment-Related Practices, Absolute Firearm(S), Communicable Disease, and Human Trafficking.
- Umbrella/Excess excludes Communicable Disease, Employment Related Practices, Total Pollution (with a Building Heating, Cooling and Dehumidifying Equipment exception and a Hostile Fire exception), Sublimits, and Sexual Abuse & Human Trafficking.
- The General Liability policy excludes firearms, but an optional $1,000,000 Active Assailant policy is included to pick up that exposure.
- To include assault and battery, abuse, and human trafficking coverage, I recommend General Liability (Option 2), quoted separately at $62,812.00, and the 2nd Excess Layer, quoted separately at $29,890.00. Neither is included in the total premium. Supplemental applications may be needed to finalize quotes for the optional coverages.

Let me know if you\u2019d like to walk through the proposal and compare the options.

Stefan"""

# ── 1. exclusion names ───────────────────────────────────────────────────────────────────────
check(ce._exclusion_topic("Absolute Firearm(S) Exclusion") == "Absolute Firearm(s)", ce._exclusion_topic("Absolute Firearm(S) Exclusion"))
check(ce._exclusion_topic("ABSOLUTE FIREARM(S) EXCLUSION") == "Absolute Firearm(s)", "from capitals")
check(ce._exclusion_topic("No Coverage for Sublimits") == "Coverage Subject to Sublimits in Underlying Insurance", "bare Sublimits")
check(ce._exclusion_topic("No Coverage for Sublimits of Insurance Endorsement") == "Coverage Subject to Sublimits in Underlying Insurance",
      "Sublimits of Insurance")
check(ce._exclusion_topic("EXCLUSION OF COVERAGE SUBJECT TO SUBLIMITS OR OTHER REDUCED LIMITS IN UNDERLYING INSURANCE")
      == "Coverage Subject to Sublimits or Other Reduced Limits in Underlying Insurance", "the long form is kept as printed")
check(pg._tidy_text("ABSOLUTE FIREARM(S) EXCLUSION", "description") == "Absolute Firearm(s) Exclusion", "proposal forms list, from capitals")
check(pg._tidy_text("Absolute Firearm(S) Exclusion", "description") == "Absolute Firearm(s) Exclusion", "proposal forms list, mixed case")
check(pg._tidy_text("A-(VIII)", "am_best_rating") == "A-(VIII)" and pg._tidy_text("CG 21 47 (S)", "description") == "CG 21 47 (S)",
      "a rating size and a code in brackets keep their capitals")

# ── 2. exclusions Stefan states in his highlights ────────────────────────────────────────────
LINES = ["General Liability", "Umbrella/Excess", "Active Assailant"]
st = ce.stated_exclusions(HIGHLIGHTS, LINES)
check(st == {"Umbrella/Excess": ["Assault & Battery", "Abuse & Molestation", "Human Trafficking"]}, st)
check(ce.stated_exclusions("The umbrella liability excludes firearms.", LINES) == {"Umbrella/Excess": ["Firearms"]},
      "'umbrella liability' is the umbrella, not the general liability")
check(ce.stated_exclusions("The liability policy excludes firearms but we added an active assailant policy for assault.", LINES)
      == {"General Liability": ["Firearms"]}, "only what comes before 'but' is the exclusion")
check(ce.stated_exclusions("Assault & battery is still excluded on the GL.", LINES) == {"General Liability": ["Assault & Battery"]},
      "'X is excluded on the GL'")
for quiet in ("policy excludes firearms but we included optional active assailant policy.",      # names no line
              "Human trafficking is still excluded like the expiring policy.",                 # names no line
              "The umbrella does not exclude assault & battery.",
              "The umbrella no longer excludes abuse.",
              "There is no assault & battery exclusion on the umbrella.",
              "We removed the liquor exclusion from the umbrella.",
              "The umbrella includes assault & battery coverage.",
              "The property policy excludes flood.",                                           # not a line in the proposal
              ""):
    check(ce.stated_exclusions(quiet, LINES) == {}, f"nothing added for: {quiet!r}")
check(ce.stated_exclusions("The umbrella excludes abuse.", ["General Liability"]) == {}, "a line that is not in the proposal")

ctx = ce.build_email_context(copy.deepcopy(DATA), ANSWERS)
by = {c["coverage"]: c for c in ctx["coverages"]}
check(by["Umbrella/Excess"]["key_exclusions"][-1] == "Assault & Battery" and by["Umbrella/Excess"]["stated_exclusions"] == ["Assault & Battery"],
      f"the stated exclusion the forms list does not name is added: {by['Umbrella/Excess']['key_exclusions']}")
check(sum("Trafficking" in x for x in by["Umbrella/Excess"]["key_exclusions"]) == 1
      and not any(x in ("Abuse & Molestation", "Human Trafficking") for x in by["Umbrella/Excess"]["key_exclusions"]),
      "abuse and trafficking are already on the forms list: not added twice")
check("stated_exclusions" not in by["General Liability"], "nothing stated for the General Liability")
b = ctx["exclusion_bullets"]
check(b[0] == "General Liability policy excludes Cannabis (with Hemp exception), Employment-Related Practices, Absolute "
              "Firearm(s), Communicable Disease, and Human Trafficking.", b[0])
check(b[1] == "Umbrella/Excess excludes Communicable Disease, Employment Related Practices, Total Pollution (with a Building "
              "Heating, Cooling and Dehumidifying Equipment exception and a Hostile Fire exception), Coverage Subject to "
              "Sublimits in Underlying Insurance, Sexual Abuse & Human Trafficking, and Assault & Battery.", b[1])
plain = ce.build_email_context(copy.deepcopy(DATA), {})
check(not any("Assault" in x for x in plain["exclusion_bullets"]), "without the highlight, nothing is added")

# ── 3. the sublimit sentence reads the Coverage Limits table ─────────────────────────────────
sub = copy.deepcopy(DATA)
sub["coverages"]["general_liability"]["limits"] += [
    {"description": "Assault and Battery \u2014 Each Event", "limit": "$300,000"},
    {"description": "Assault and Battery \u2014 Aggregate", "limit": "$300,000"},
    {"description": "Sexual Abuse - Each Act", "limit": "$1,000,000"}]
note = ce.build_email_context(sub, {})["sublimit_note"]
check(note == "Because the excess policy excludes coverage that is sublimited in the underlying policy, the excess limit does "
              "not apply above the $300,000 Assault and Battery limit in the General Liability policy.", note)
full = copy.deepcopy(DATA)
full["coverages"]["general_liability"]["limits"] += [{"description": "Assault and Battery - Each Event", "limit": "$1,000,000"}]
check(ce.build_email_context(full, {})["sublimit_note"] == "", "a coverage written at the full occurrence limit is not a sublimit")
check(ce.build_email_context(copy.deepcopy(DATA), {})["sublimit_note"] == "", "no sublimit, no sentence")
opt = copy.deepcopy(DATA)
opt["coverages"]["general_liability_alt_1"]["limits"] = [{"description": "Per Occurrence", "limit": "$1,000,000"},
                                                         {"description": "Assault and Battery - Each Event", "limit": "$100,000"}]
check(ce.build_email_context(opt, {})["sublimit_note"] == "", "an option that is not in the program does not write the sentence")
legacy = copy.deepcopy(DATA)
legacy["coverages"]["general_liability"]["additional_coverages"] = [{"description": "Limited Assault and Battery", "limit": "$300,000"}]
check("$300,000 Limited Assault and Battery limit" in ce.build_email_context(legacy, {})["sublimit_note"], "additional_coverages read as before")
with_note = ce.build_email_context(sub, ANSWERS)["exclusion_bullets"]
check(with_note[1].endswith("and Assault & Battery. " + note), "the sentence follows the umbrella bullet, after the stated exclusion")

# ── 4. alternatives, optional excess quotes, optional coverages ──────────────────────────────
oc = {c["coverage"]: c for c in ctx["optional_coverages"]}
check(oc["General Liability (Option 2)"].get("alternative_to") == "General Liability"
      and oc["General Liability (Option 2)"]["premium_difference"] == "$18,115.30 more", oc["General Liability (Option 2)"])
check(oc["2nd Excess Layer"].get("excess_option_beside") == "Umbrella/Excess" and "alternative_to" not in oc["2nd Excess Layer"],
      "an optional excess layer beside the umbrella is an excess option")
check("alternative_to" not in oc["Cyber"] and "excess_option_beside" not in oc["Cyber"], "Cyber is an optional coverage")
facts = ce._context_to_prompt(ctx)
alt_line = next(ln for ln in facts.split("\n") if ln.startswith("ALTERNATIVE QUOTES"))
rec_line = next(ln for ln in facts.split("\n") if ln.startswith("RECOMMENDED OPTIONAL COVERAGES"))
check("General Liability (Option 2) at $62,812, against $44,696.70 for the proposed General Liability ($18,115.30 more)" in alt_line, alt_line)
check("2nd Excess Layer at $29,890, an optional excess quote; the proposed Umbrella/Excess is $7,104.07" in alt_line, alt_line)
check("Never call an alternative recommended." in alt_line and "Supplemental applications" not in alt_line,
      "the closing sentence goes on the last optional bullet, not here")
check(rec_line.startswith("RECOMMENDED OPTIONAL COVERAGES, not included in the total premium: Cyber (quoted separately at $3,476.42).")
      and "General Liability (Option 2)" not in rec_line and "Excess Layer" not in rec_line, rec_line)
check('close with: "Supplemental applications may be needed to finalize quotes for the optional coverages."' in rec_line,
      "Stefan's wording for optional coverages is unchanged")
no_cyber = copy.deepcopy(DATA)
del no_cyber["coverages"]["cyber"]
f2 = ce._context_to_prompt(ce.build_email_context(no_cyber, ANSWERS))
check("RECOMMENDED OPTIONAL COVERAGES" not in f2 and 'Close that bullet with: "Supplemental applications' in f2,
      "alternatives only: no 'recommended' block, and the closing sentence goes on the alternatives bullet")
only_optional = copy.deepcopy(DATA)
del only_optional["coverages"]["general_liability_alt_1"], only_optional["coverages"]["umbrella_layer_2"]
f3 = ce._context_to_prompt(ce.build_email_context(only_optional, {}))
check("ALTERNATIVE QUOTES" not in f3 and "RECOMMENDED OPTIONAL COVERAGES" in f3, "no alternatives: the facts read as before")
second_gl = copy.deepcopy(DATA)                       # a second GL policy that binds is not an alternative
second_gl["coverages"]["general_liability_alt_1"] = {"carrier": "Kinsale Insurance Company", "total_premium": 9000}
c2 = ce.build_email_context(second_gl, {})
check(any(c["coverage"].startswith("General Liability (") for c in c2["coverages"])
      and not any(c.get("alternative_to") for c in c2["optional_coverages"]), "a second policy in the program is a line, not an alternative")

# the facts: grammar and whole dollars
check("versus expiring $48,451, an increase of" in facts, [ln for ln in facts.split("\n") if ln.startswith("HEADLINE")])
check(".00" not in facts and "$44,696.70" in facts, "whole dollars without cents, cents kept where there are any")
down = copy.deepcopy(DATA)
down["expiring_premiums"] = {"general_liability": 60000, "umbrella": 9000}
check(", a decrease of " in ce._context_to_prompt(ce.build_email_context(down, {})), "a decrease")
flat = {"client_info": {"named_insured": "X LLC"}, "coverages": {"general_liability": {"carrier": "A", "total_premium": 100}},
        "expiring_premiums": {"general_liability": 100}}
check("the same as expiring" in ce._context_to_prompt(ce.build_email_context(flat, {})), "no change is said as no change")

# ── 5. the rules the model is given ──────────────────────────────────────────────────────────
rules = ce._SYSTEM_PROMPT
for needle in ("State each exclusion once.", "available, not recommended", "use his description",
               "every bullet starts with a hyphen and one space and stays on one line", "no blank line between bullets",
               'without ".00"'):
    check(needle in rules, f"rule: {needle}")
check("Proposed carriers are" in rules and "recommended but not included in the total premium" in rules, "the house style sample is unchanged")

# ── 6. the finish, on the draft Stefan saw ───────────────────────────────────────────────────
_FakeClient.reply = SEEN
r = ce.draft_email(ctx)
body = r["body"]
L = body.split("\n")
check("Firearm(S)" not in body and "Absolute Firearm(s)" in body, "Firearm(s)")
check("- " + b[0] in L and "- " + b[1] in L, "both exclusion bullets, as built from the forms list and his highlights")
check(body.count("policy excludes Cannabis") == 1 and body.count("Umbrella/Excess excludes") == 1, "each exclusion list once")
check(", Sublimits, and" not in body, "the old wording is gone")
check("- The General Liability policy excludes firearms, but an optional $1,000,000 Active Assailant policy is included to pick up "
      "that exposure." in L, "the highlight bullet that mentions an exclusion is kept")
check("- General Liability has a $5,000 per-occurrence deductible. Human trafficking remains excluded, as it was under the "
      "expiring policy." in L, "the deductible bullet is kept")
check("$62,812, and" in body and "$29,890." in body and ".00" not in body, "whole dollars without cents")
check("$10,999.77" in body, "cents kept where there are any")
check(r["missing_exclusions"] == [], r["missing_exclusions"])
i_key = L.index("The key points are:")
check(L[i_key - 1] == "" and all(x.startswith("- ") for x in L[i_key + 1:i_key + 6]) and L[i_key + 6] == "",
      "lead-in, five bullets with no blank line between them, then one blank line")
check(L[-1] == "Stefan" and L[-2] == "" and not any(x != x.strip() for x in L) and "\n\n\n" not in body, "paragraph spacing")
check(ce.clean_for_paste(body) == body, "cleaning it again changes nothing")
sent = _FakeClient.last_messages[1]["content"]
check("ALTERNATIVE QUOTES" in sent and "and Assault & Battery." in sent, "the model is given the alternatives and the full bullets")

# a list of exclusions the model wrote on its own is still replaced, merged or not
_FakeClient.reply = SEEN.replace("- General Liability policy excludes Cannabis", "- Please note the General Liability policy excludes Cannabis")
check(ce.draft_email(ctx)["body"].count("excludes Cannabis") == 1 and "lease note" not in ce.draft_email(ctx)["body"], "a 'Please note' list is replaced")
check(ce._is_exclusion_line("- General Liability policy excludes A, and the Umbrella/Excess excludes B."), "a merged list is a list")
check(ce._is_exclusion_line("- Umbrella/Excess excludes Total Firearms. Because the excess policy excludes coverage that is sublimited "
                            "in the underlying policy, the excess limit does not apply above the $300,000 Assault and Battery limit."),
      "a list with the sublimit sentence is a list")
for keep in ("- The policy excludes firearms, but we included an optional active assailant policy.",
             "- Human trafficking is an exclusion on the expiring policy as well.",
             "- The umbrella excludes abuse; an option to add it back is available.",
             "- General Liability deductible is $5,000; the policy excludes liquor.",
             "Let me know if you have questions about the exclusions."):
    check(not ce._is_exclusion_line(keep), f"kept: {keep}")

# ── 7. clean text for pasting ────────────────────────────────────────────────────────────────
messy = ("\n\nHi Sam,\r\n\r\n\r\nAttached, is the **finalized** proposal\u00a0for Hampton Inn \u2014 a $3,000.00 increase.  \n"
         "Proposed carriers are A for General Liability.\n\n"
         "The key points are:\n\n"
         "\u2022 Property includes a $10,000.00 deductible\tand 3% wind.\n\n"
         "* General Liability deductible is $2,500\n  per claim for 2026\u20132027.\n"
         "1. Umbrella/Excess follows form.\n"
         "\u2013 Cyber is recommended but not included.\n"
         "Let me know if you have questions.\n\n\n"
         "-$2,750.00 is the credit.\n"
         "# Thanks\n"
         "Stefan   \n\n")
clean = ce.clean_for_paste(messy)
want = ("Hi Sam,\n\n"
        "Attached, is the finalized proposal for Hampton Inn - a $3,000 increase.\n\n"
        "Proposed carriers are A for General Liability.\n\n"
        "The key points are:\n"
        "- Property includes a $10,000 deductible and 3% wind.\n"
        "- General Liability deductible is $2,500 per claim for 2026-2027.\n"
        "- Umbrella/Excess follows form.\n"
        "- Cyber is recommended but not included.\n\n"
        "Let me know if you have questions.\n\n"
        "-$2,750 is the credit.\n\n"
        "Thanks\n\n"
        "Stefan")
check(clean == want, "clean_for_paste:\n" + clean)
check(ce.clean_for_paste(clean) == clean, "idempotent")
check(ce.clean_for_paste("") == "" and ce.clean_for_paste(None) == "", "empty")
house = ("Hi Ajit,\n\nAttached, is the finalized proposal for AC Hotel Orlando with a $87,053.27 decrease, or 30.7%.\n\n"
         "The key points are:\n- Property includes a $10,000 property damage deductible.\n- Crime and Cyber are recommended but not "
         "included in the total premium; Cyber was quoted separately at $3,476.42.\n\nLet me know if you have any questions.\n\n"
         "Enjoy your weekend.\n\nStefan")
check(ce.clean_for_paste(house) == house, "an email already in the house style is not touched")
check(not any(ch in clean for ch in "\t\u00a0\u2022\u2013\u2014*#\r"), "no tabs, odd spaces, bullet characters, long dashes or markdown")

# ── 8. the screen ────────────────────────────────────────────────────────────────────────────
page = open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "templates", "proposal_web.html"),
            encoding="utf-8").read()
check("(from your highlights)" in page and "c.stated_exclusions" in page, "the check box marks an exclusion taken from the highlights")
check("'text/plain': new Blob([body]" in page, "Copy Email still carries the body as plain text (see email_copy_bullets_test)")

print(f"client_email_review_test: {PASS} checks passed")
