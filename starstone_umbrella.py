"""
starstone_umbrella.py - standing rules for StarStone umbrella / excess quotes (Dec 22 2026).

Stefan (Dec 22 2026, Cherry Hospitality LLC): StarStone umbrellas come off Great Point's
UmbrellaPro system (StarStone National or StarStone Specialty as the lead carrier). On every one:

  1. Binding Subjectivities - the Application For Insurance entry fields the quote lists under
     "(Loss History - General Liability)" never print. They are boxes on the online application,
     not requirements of the client:
         Loss Run Valuation Date / Premium / # of Claims / Total Paid / Total Reserved
     (once per loss year). The loss runs line itself ("Upload Currently Valued General Liability
     Loss Runs ...") stays. That part lives in subjectivity_rules.py with the other removals.

  2. Binding Subjectivities - the application questions the quote is written on are added with
     their answers (no prior serious claims, GL loss thresholds, vendor contracts, safety director,
     accident investigation, loss control program, exterior corridors, trafficking, tenant
     changes). Wording kept from the application screens, typos tidied.

  3. Umbrella section - the quote's "Minimum Requirements for Underlying Limits of Insurance
     (Where Applicable)" table prints after Underlying Insurance. It is read from the quote; when
     the quote text does not carry it (an older session, a line added on the review screen) the
     table as Great Point printed it in Nov 2026 is used and a review note says so. The table's
     footnote ("* A Self Insured (Retained Limit) Endorsement ...") prints under the table and
     no longer as a subjectivity.

Everything is deterministic and idempotent. The extraction pass runs once; the generator calls
the same functions as a safety net for sessions that never went through it.
"""

import logging
import re

logger = logging.getLogger(__name__)

_STARSTONE_RE = re.compile(r"star\s*stone", re.I)
ANSWERS_FLAG = "starstone_application_answers"
REQUIREMENTS_KEY = "minimum_underlying_requirements"
REQUIREMENTS_TITLE = "Minimum Requirements for Underlying Limits of Insurance (Where Applicable)"


def _is_umbrella_key(key):
    k = str(key or "").lower()
    return k.startswith("umbrella") or k.startswith("excess_liability") or k in ("excess", "excess_layer_2",
                                                                               "excess_layer_3")


def _is_lead_key(key):
    """The umbrella that sits on the primary policies (and its competing quotes), not a higher layer."""
    k = str(key or "").lower()
    return k == "umbrella" or k.startswith("umbrella_alt_") or k in ("excess_liability", "excess")


def is_starstone_umbrella(key, cov):
    return (isinstance(cov, dict) and _is_umbrella_key(key)
            and bool(_STARSTONE_RE.search(str(cov.get("carrier") or ""))))


def _text(item):
    if isinstance(item, dict):
        for k in ("description", "text", "subjectivity", "condition", "item", "name"):
            if isinstance(item.get(k), str) and item[k].strip():
                return item[k]
        return ""
    return item if isinstance(item, str) else ""


def _norm(s):
    t = str(s or "").replace("’", "'").replace("–", "-").replace("—", "-").lower()
    t = re.sub(r"^[\s☐☑☒\-\*•]*(?:\(?\d{1,2}[.)]\s*)?", "", t)
    return re.sub(r"\s+", " ", t).strip()


# ─── 1. Application entry fields (used by subjectivity_rules.clean_items) ───────────────────

_LOSS_HISTORY_TAG_RE = re.compile(r"\(\s*loss history\s*[-/:]?\s*general liability\s*\)")
_INSTRUCTION_RE = re.compile(r"\b(?:upload|provide|attach|submit|send|complete|select|sign)\b")


def is_loss_history_entry_field(t):
    """`t` is one normalised subjectivity. True for a bare field name of the application's
    Loss History - General Liability tab ("premium (loss history - general liability)"), false
    for the loss runs line, which asks for something."""
    m = _LOSS_HISTORY_TAG_RE.search(t or "")
    if not m:
        return False
    label = (t[:m.start()] + " " + t[m.end():]).strip(" .:;-")
    if not label or _INSTRUCTION_RE.search(label):
        return False
    parts = [p for p in re.split(r"[,;/]|\band\b", label) if p.strip()]
    return all(len(p.split()) <= 5 for p in parts)


def is_retained_limit_footnote(t):
    """The footnote of the minimum requirements table, which quotes list among the subject-to items."""
    return "self insured (retained limit) endorsement" in (t or "") and "underlying limits to be paid" in t


# ─── 2. Application answers ─────────────────────────────────────────────────────────────────

ANSWERS_LEAD_IN = ("StarStone application answers: the quote is based on the answers below. "
                   "Tell us before binding if any of them is not correct.")

# (short name, question as the application asks it, answer, test on a normalised item that
#  tells the question is already on the list)
APPLICATION_ANSWERS = (
    ("prior serious claims",
     "Has the Insured ever (total years of ownership/operations) experienced a claim involving one or "
     "more of (1) Fatality, (2) Severe Burns, (3) Traumatic Brain Injury, (4) Dismemberment / Amputation, "
     "(5) Paralysis, (6) Loss of or impairment of eyesight and/or hearing and severe scarring, (7) Any type "
     "of assault, including but not limited to sexual assault or battery, rape, molestation or sexual abuse, "
     "(8) fungus/lead exposure?",
     "No",
     lambda t: "fatality" in t and "severe burns" in t),
    ("GL loss thresholds",
     "For General Liability, (1) does the aggregate incurred loss total for the last 3 years (current period "
     "and two prior) that the Insured has been in business exceed $300,000, and/or (2) has there been any "
     "single claim in the last 3 years (current period and two prior) over $100,000, or (3) has the Insured "
     "ever been sued for BI or PD of $250,000 or more?",
     "No",
     lambda t: "aggregate incurred loss" in t),
    ("vendor contracts",
     "Prior to performing any work at an Insured location, are all Vendors, Suppliers and Contractors "
     "required to have a signed contract in place that requires (1) a Hold Harmless & Indemnification "
     "Agreement in favor of the Insured, (2) the maintenance of at least $1M of GL coverage, (3) a "
     "Certificate of Insurance (updated annually) showing the Insured added as Additional Insured?",
     "Yes",
     lambda t: "hold harmless" in t and re.search(r"vendors?|contractors?", t) is not None),
    ("safety director",
     "Does the Insured employ a Safety Director?",
     "Yes",
     lambda t: "safety director" in t),
    ("accident investigation",
     "Is there an Accident Investigation procedure in place?",
     "Yes",
     lambda t: "accident investigation" in t),
    ("loss control program",
     "Is there a Loss Control/Safety Program in place?",
     "Yes",
     lambda t: re.search(r"loss control\s*/?\s*(?:and\s+)?safety program", t) is not None),
    ("exterior corridors",
     "Is any scheduled location a Hotel / Motel with guest rooms that open to an \"exterior corridor\" "
     "(doors visible / accessible from the exterior of the building)?",
     "No",
     lambda t: "exterior corridor" in t),
    ("trafficking",
     "Is Ownership and/or Management aware of any Human Trafficking / Sex Trafficking / Labor Trafficking "
     "or Prostitution occurring on the premises of any scheduled location?",
     "No",
     lambda t: "trafficking" in t and "aware" in t),
    ("tenant changes",
     "Has the occupancy type and/or operations of any tenant changed within the last 12 months?",
     "No",
     lambda t: "occupancy type" in t and "tenant" in t),
)


def _answer_line(question, answer):
    return f"{question} Answer: {answer}"


def add_application_answers(items):
    """Return (items, added names). Answers already on the list (the quote's own wording, an
    edited line) are left alone, so this can run any number of times."""
    items = list(items) if isinstance(items, list) else ([] if items is None else [items])
    norms = [_norm(_text(x)) for x in items]
    missing = [(n, q, a) for n, q, a, test in APPLICATION_ANSWERS if not any(t and test(t) for t in norms)]
    if not missing:
        return items, []
    new = [_answer_line(q, a) for _n, q, a in missing]
    if not any("starstone application answers" in t for t in norms):
        new.insert(0, ANSWERS_LEAD_IN)
    # They follow the application's own block on the list: after the last Loss History line,
    # else after the "Signed Application For Insurance" line, else at the end.
    at = None
    for i, t in enumerate(norms):
        if _LOSS_HISTORY_TAG_RE.search(t):
            at = i + 1
    if at is None:
        for i, t in enumerate(norms):
            if "application for insurance" in t:
                at = i + 1
                break
    if at is None:
        at = len(items)
    return items[:at] + new + items[at:], [n for n, _q, _a in missing]


def standing_subjectivities(key, cov, items):
    """Generator safety net: a StarStone umbrella that never went through the extraction pass
    (older session, added on the review screen) still prints the answers. One that did is left
    exactly as the review screen saved it, so a line taken off there stays off."""
    if not is_starstone_umbrella(key, cov) or cov.get(ANSWERS_FLAG):
        return items
    out, _added = add_application_answers(items)
    return out


# ─── 3. Minimum Requirements for Underlying Limits of Insurance ─────────────────────────────

STANDARD_FOOTNOTE = ("* A Self Insured (Retained Limit) Endorsement is made part of this policy that requires "
                     "the underlying limits to be paid, whether by the scheduled underlying insurance or "
                     "otherwise, before the Umbrella coverage will respond.")
_NO_EROSION = "Defense Costs Do Not Erode the Retained Limits listed above"
# As printed on Great Point's StarStone National and StarStone Specialty quotes, Nov 2026.
STANDARD_REQUIREMENTS = (
    ("General Liability", ("$1,000,000 Per Occurrence*", "$2,000,000 General Aggregate*",
                           "$1,000,000 Products/Completed Operations Aggregate*",
                           "$1,000,000 Each Occurrence Personal & Advertising Injury", _NO_EROSION)),
    ("Automobile Liability", ("$1,000,000 CSL*", "$1,000,000 if Hired and Non-Owned*", _NO_EROSION)),
    ("Employee Benefits", ("$1,000,000 Each Claim*", "$1,000,000 Aggregate", _NO_EROSION)),
    ("Employers Liability", ("$500,000 Each Accident*", "$500,000 Disease Policy Limit*",
                             "$500,000 Disease Each Employee", _NO_EROSION)),
    ("Non-Profit Directors & Officers Liability – (Solely for Condo & Co-Op Exposures; Where Applicable)",
     ("Retained Limits", "$1,000,000 Wrongful Act", "$1,000,000 Aggregate",
      "Defense cost follows Schedule of Underlying Insurance")),
    ("Liquor Liability", ("Retained Limits", "$1,000,000 Wrongful Act", "$1,000,000 Aggregate", _NO_EROSION)),
    ("Garage Keepers Legal Liability (Where applicable)",
     ("Retained Limits", "$1,000,000 Each Occurrence",
      "Defense costs do not erode the Retained Limits listed above")),
)

_HEADING_RE = re.compile(r"minimum\s+requirements?\s+for\s+underlying\s+limits?(?:\s+of\s+insurance)?"
                         r"(?:\s*\(\s*where\s+applicable\s*\))?\s*:?", re.I)
_TABLE_END_RE = re.compile(r"^\s*(?:-{2,}\s*page\b|quotation control number|schedule of underlying|"
                           r"terms and conditions|subject conditions)", re.I)
_COLUMN_HEAD_RE = re.compile(r"^\s*coverage\s+minimum\s+retained\s+limits?\s*$", re.I)
_VALUE_START_RE = re.compile(r"\$\s?\d|\bretained limits\b|\bdefense costs?\b", re.I)
_VALUE_LINE_RE = re.compile(r"^(?:\$\s?\d|retained limits\b|defense costs?\b|the retained limits\b)", re.I)
_DEFENSE_RE = re.compile(r"\bdefense costs?\b", re.I)
_ROW_DONE_RE = re.compile(r"(?:listed above|schedule of underlying insurance)\.?\s*$", re.I)


def _split_line(line):
    """(label part, value part) of one line of the table. The label column starts at the left
    edge; the value column follows a gap, or starts at the first dollar amount / 'Retained Limits'
    when the text came through without its columns."""
    if not line.strip():
        return "", ""
    if line[:1].isspace():
        return "", line.strip()
    s = line.rstrip()
    m = re.search(r"\s{2,}", s)
    if m:
        return s[:m.start()].strip(), s[m.end():].strip()
    if _VALUE_LINE_RE.match(s):
        return "", s.strip()
    v = _VALUE_START_RE.search(s)
    if v and v.start() > 0:
        return s[:v.start()].strip(), s[v.start():].strip()
    return s.strip(), ""


def _tidy_values(values):
    """One entry per limit or note: a defense note that ran onto a limit's line gets its own
    entry and a note wrapped over two lines is joined."""
    out = []
    for v in values:
        v = re.sub(r"\s+", " ", v).strip()
        if not v:
            continue
        d = _DEFENSE_RE.search(v)
        pieces = [v[:d.start()].strip(), v[d.start():].strip()] if d and d.start() > 0 else [v]
        for p in pieces:
            if not p:
                continue
            if out and not _VALUE_LINE_RE.match(p) and not p.startswith("("):
                out[-1] = f"{out[-1]} {p}"
            elif out and re.match(r"the retained limits\b", p, re.I):
                out[-1] = f"{out[-1]} {p}"
            else:
                out.append(p)
    return out


def read_minimum_requirements(text):
    """{"rows": [{"coverage", "limits": [...]}], "footnote"} from one quote's text, or None when
    the table is not there or does not read cleanly (the caller then uses the standing table)."""
    if not isinstance(text, str):
        return None
    m = _HEADING_RE.search(text)
    if not m:
        return None
    lines = text[m.end():].split("\n")
    rows, footnote, cur, last_had_label, started = [], [], None, False, False
    for raw in lines[:80]:
        line = raw.replace("\t", "    ").replace("\u00a0", " ")
        if _TABLE_END_RE.match(line):
            break
        if _COLUMN_HEAD_RE.match(line):
            started = True
            continue
        if not line.strip():
            if footnote:
                break
            continue
        if line.lstrip().startswith("*") or footnote:
            footnote.append(line.strip())
            continue
        label, value = _split_line(line)
        if label:
            done = cur is None or _ROW_DONE_RE.search(" ".join(cur["values"][-1:]) or "")
            if cur is None or not last_had_label or done:
                cur = {"labels": [label], "values": []}
                rows.append(cur)
            else:
                cur["labels"].append(label)
            last_had_label = True
        else:
            if cur is None:
                if started:
                    return None
                continue
            last_had_label = False
        if value and cur is not None:
            cur["values"].append(value)
    out = []
    for r in rows:
        label = re.sub(r"\s+", " ", " ".join(r["labels"])).strip()
        values = _tidy_values(r["values"])
        # "Garage Keepers Legal Liability   (Where applicable) Retained Limits"
        if values:
            pm = re.match(r"(\([^)]{3,40}\))\s*(.*)$", values[0])
            if pm:
                label = f"{label} {pm.group(1)}"
                values = ([pm.group(2)] if pm.group(2) else []) + values[1:]
        label = re.sub(r"\bSoley\b", "Solely", label)
        out.append({"coverage": label, "limits": values})
    if not _reads_cleanly(out):
        return None
    note = re.sub(r"\s+", " ", " ".join(footnote)).strip()
    if not note and any("*" in v for r in out for v in r["limits"]):
        note = STANDARD_FOOTNOTE
    return {"rows": out, "footnote": note}


def _reads_cleanly(rows):
    if len(rows) < 4 or not any(r["coverage"].lower() == "general liability" for r in rows):
        return False
    for r in rows:
        if not r["coverage"] or len(r["coverage"]) > 120 or "$" in r["coverage"]:
            return False
        if not any("$" in v for v in r["limits"]) or any(len(v) > 130 for v in r["limits"]):
            return False
    return True


def standard_requirements():
    return {"rows": [{"coverage": c, "limits": list(v)} for c, v in STANDARD_REQUIREMENTS],
            "footnote": STANDARD_FOOTNOTE, "source": "standard"}


def _usable(req):
    return (isinstance(req, dict) and isinstance(req.get("rows"), list)
            and any(isinstance(r, dict) and r.get("coverage") and r.get("limits") for r in req["rows"]))


def prints_minimum_requirements(key, cov):
    """True when this coverage's section carries the table: a StarStone lead umbrella always, a
    higher StarStone layer only when its own quote printed one."""
    if not is_starstone_umbrella(key, cov):
        return False
    return _is_lead_key(key) or _usable(cov.get(REQUIREMENTS_KEY))


def minimum_requirements_for(key, cov):
    """What the generator prints for this coverage (None for anything but a StarStone umbrella)."""
    if not prints_minimum_requirements(key, cov):
        return None
    req = cov.get(REQUIREMENTS_KEY)
    return req if _usable(req) else standard_requirements()


# ─── Extraction pass ────────────────────────────────────────────────────────────────────────

def run_starstone_umbrella_pass(data, items=None):
    """Runs after extraction, before the subjectivity rules. Returns the review-screen notes."""
    notes = []
    covs = data.get("coverages") if isinstance(data, dict) else None
    if not isinstance(covs, dict):
        return notes
    keys = [k for k, c in covs.items() if is_starstone_umbrella(k, c)]
    if not keys:
        return notes
    read, source = None, ""
    for it in items or []:
        if not isinstance(it, dict):
            continue
        got = read_minimum_requirements(it.get("text") or "")
        if got:
            read, source = got, str(it.get("filename") or "")
            break
    # The table goes on the umbrella that sits on the primary policies. A StarStone quote that
    # was filed as a higher layer still gets the table its own text prints.
    table_keys = [k for k in keys if _is_lead_key(k)] or (keys[:1] if read else [])
    for key in keys:
        cov = covs[key]
        parts = []
        if key in table_keys:
            if read:
                cov[REQUIREMENTS_KEY] = dict(read, source="quote", source_file=source)
                parts.append(f"minimum underlying limits table read from '{source}' ({len(read['rows'])} coverages)")
            elif not _usable(cov.get(REQUIREMENTS_KEY)):
                cov[REQUIREMENTS_KEY] = standard_requirements()
                notes.append(f"REVIEW REQUIRED - StarStone umbrella ({key}): the Minimum Requirements for "
                             f"Underlying Limits table was not found in the quote text, so the standard "
                             f"StarStone table (Nov 2026) is printed. Check it against the quote.")
        if not cov.get(ANSWERS_FLAG):
            subs = cov.get("subjectivities")
            if isinstance(subs, (str, dict)):
                subs = [subs]
            subs, added = add_application_answers(subs if isinstance(subs, list) else [])
            cov["subjectivities"] = subs
            cov[ANSWERS_FLAG] = True
            if added:
                parts.append(f"{len(added)} application answer{'s' if len(added) != 1 else ''} added to its "
                             f"subjectivities")
        if parts:
            notes.append(f"StarStone umbrella ({key}): " + "; ".join(parts) + " per the standing rule.")
        logger.info(f"StarStone umbrella [{key}]: {parts or 'nothing to add'}")
    if notes:
        ws = data.get("warnings")
        if not isinstance(ws, list):
            ws = [ws] if isinstance(ws, str) and ws.strip() else []
        data["warnings"] = ws + notes
    return notes
