"""
Client-facing renewal email builder for the proposal generator.

Takes the same extracted/edited proposal data used to build the DOCX and produces
a copy-paste email to the insured: a short coverage summary (line, carrier, key
limit) plus the premium comparison (total and per-line increase/decrease) pulled
from the same expiring-vs-proposed logic the Premium Summary page uses.

Two entry points:
  build_email_context(data) -> dict   deterministic facts, no AI
  draft_email(context, instruction, previous) -> {"subject","body"}   AI-written
"""

import os
import re
import logging

import carrier_names
from proposal_generator import (
    _alt_label,
    _clean_carrier_name,
    _parse_currency,
    fmt_currency_cents,
    _is_high_risk_exclusion,
    _is_exclusion_form,
    _proper_case,
)

logger = logging.getLogger(__name__)

# Mirrors the Premium Summary display names so the email and the document agree.
COVERAGE_LABELS = {
    "property": "Property",
    "property_alt_1": "Property (Option 2)",
    "property_alt_2": "Property (Option 3)",
    "excess_property": "Excess Property (Layer 1)",
    "excess_property_2": "Excess Property (Layer 2)",
    "general_liability": "General Liability",
    "general_liability_alt_1": "General Liability (Option 2)",
    "general_liability_alt_2": "General Liability (Option 3)",
    "umbrella": "Umbrella / Excess 1",
    "umbrella_alt_1": "Umbrella / Excess 2",
    "umbrella_alt_2": "Umbrella / Excess 3",
    "umbrella_alt_3": "Umbrella / Excess 4",
    "umbrella_layer_2": "2nd Excess Layer",
    "umbrella_layer_3": "3rd Excess Layer",
    "umbrella_layer_4": "4th Excess Layer",
    "excess_liability": "Excess Liability",
    "excess": "Excess Liability",
    "workers_comp": "Workers Compensation",
    "workers_compensation": "Workers Compensation",
    "workers_compensation_alt_1": "Workers Comp (Option 2)",
    "commercial_auto": "Commercial Auto",
    "flood": "Flood",
    "wind": "Wind / Named Storm",
    "earthquake": "Earthquake",
    "epli": "EPLI",
    "cyber": "Cyber",
    "cyber_alt_1": "Cyber (Option 2)",
    "terrorism": "Terrorism / TRIA",
    "crime": "Crime",
    "inland_marine": "Inland Marine",
    "equipment_breakdown": "Equipment Breakdown",
    "liquor_liability": "Liquor Liability",
    "excess_liquor_liability": "Excess Liquor Liability",
    "innkeepers": "Innkeepers Legal Liability",
    "environmental": "Environmental",
}

_EXPIRING_KEY_MAP = {
    "general_liability": ["general_liability", "gl"],
    "workers_comp": ["workers_comp", "workers_compensation"],
    "workers_compensation": ["workers_comp", "workers_compensation"],
    "commercial_auto": ["commercial_auto", "auto"],
    "equipment_breakdown": ["equipment_breakdown", "boiler_machinery"],
}

# Limit descriptions worth quoting in a client email, most representative first.
_KEY_LIMIT_HINTS = [
    "total insured value", "tiv", "blanket limit", "limit of liability",
    "each occurrence", "occurrence limit", "per occurrence",
    "general aggregate", "aggregate limit", "each accident",
    "employers liability", "policy limit", "limit",
]


def _num(val):
    if val in (None, "", 0):
        return 0.0
    if isinstance(val, str):
        return _parse_currency(val) or 0.0
    try:
        return float(val)
    except (TypeError, ValueError):
        return 0.0


def _fmt_delta(amount):
    """Sign-aware currency so a credit reads -$2,750.00, not $-2,750.00."""
    if amount < 0:
        return "-" + fmt_currency_cents(abs(amount))
    return fmt_currency_cents(amount)


def _expiring_for(key, expiring, expiring_details):
    """Same lookup order the Premium Summary page uses."""
    if expiring_details:
        for k in [key] + _EXPIRING_KEY_MAP.get(key, []):
            detail = expiring_details.get(k)
            if isinstance(detail, dict):
                amt = _num(detail.get("premium") or detail.get("total_premium"))
                if amt:
                    return amt
    if expiring:
        for k in [key] + _EXPIRING_KEY_MAP.get(key, []):
            amt = _num(expiring.get(k))
            if amt:
                return amt
    return 0.0


def _deductible_rows(cov):
    """A coverage's deductible schedule as (label, text) rows; text is what the email states."""
    out = []
    for d in (cov.get("deductibles") or []):
        if isinstance(d, dict):
            desc = str(d.get("description") or d.get("peril") or "").strip()
            amt = str(d.get("amount") or d.get("deductible") or "").strip()
            if desc and amt:
                out.append((desc, f"{desc}: {amt}"))
            elif amt:
                out.append(("", amt))
        elif isinstance(d, str) and d.strip():
            text = d.strip()
            out.append((text.split(":", 1)[0] if ":" in text else text, text))
    return out


def _deductibles(cov):
    """Flatten a coverage's deductible schedule into 'label amount' strings."""
    return [text for _, text in _deductible_rows(cov)]


# ---------------------------------------------------------------------------
# A General Liability bullet states the general liability deductible, not the deductibles of the
# other coverage parts packaged in the same quote (Stefan, Dec 23 2026, Holiday Inn Ocala: "why
# does it have waiting period under the liability section? i removed EPLI from coverages being
# presented so it should have removed this section in email summary").
#
# A Southlake package prints one deductible table for the whole package: General Liability -
# BIPD and, with it, Breach Response, Employment Practices Liability, Premises Pollution Legal
# Liability, that part's "Business Interruption" and "Extra Expense" "Deductible Period" (3 Days)
# and Workplace Violence. The email read the whole table out as the General Liability
# deductibles, so the liability bullet carried an employment practices deductible after EPLI had
# been removed from the proposal, and a three-day waiting period.
#
# A row whose label names another coverage part is left out of the General Liability bullet.
# When that part is its own line in the proposal, taken out of this quote (premium_reconcile.py
# marks it embedded_in / carved_from) and without a deductible of its own, the row is stated on
# that line instead. Rows of the liability line itself stay: assault and battery, liquor, abuse,
# employee benefits, hired and non-owned auto.
# ---------------------------------------------------------------------------
_PART_DEDUCTIBLES = (
    # (part, the lines it can be in the proposal, what its deductible row is called)
    ("Employment Practices Liability", ("epli",),
     re.compile(r"employment[\s\-]*(?:related[\s\-]*)?practices?|\bepli?\b", re.I)),
    ("Breach Response / Cyber", ("cyber",),
     re.compile(r"breach\s+response|\bcyber|data\s+(?:breach|(?:&|and)\s+network)|network\s+security"
                r"|privacy\s+(?:liability|breach|event)", re.I)),
    ("Workplace Violence", ("workplace_violence",),
     re.compile(r"workplace\s+violence", re.I)),
    ("Pollution Legal Liability", ("environmental", "pollution", "pollution_liability"),
     re.compile(r"pollution\s+legal\s+liability|pollution\s+condition|professional\s+legal\s+liability"
                r"|professional\s+loss", re.I)),
    # a liability policy has no time element of its own: a waiting or deductible period in its
    # deductible table belongs to one of the parts above
    ("Business Interruption / Extra Expense", (),
     re.compile(r"business\s+(?:interruption|income)|extra\s+expense|(?:deductible|waiting)\s+period", re.I)),
)
_GL_OWN_ROW_RE = re.compile(r"general\s+liability|bodily\s+injury|property\s+damage|\bbi\s*(?:/|&|and)?\s*pd\b", re.I)
_ALT_KEY_RE = re.compile(r"_alt_\d+$")


def _base_line(key):
    return _ALT_KEY_RE.sub("", str(key or ""))


def _other_part(label):
    """The packaged coverage part a liability deductible row belongs to, or None when the row is
    the liability line's own (or says nothing about what it is for)."""
    label = str(label or "")
    if not label.strip() or _GL_OWN_ROW_RE.search(label):
        return None
    for part in _PART_DEDUCTIBLES:
        if part[2].search(label):
            return part
    return None


def _line_deductibles(key, cov):
    """(own, others) for one line. own: the rows the line's bullet states. others: on a General
    Liability line, the rows of other coverage parts as (part name, line keys, label, text)."""
    rows = _deductible_rows(cov)
    if _base_line(key) != "general_liability":
        return [text for _, text in rows], []
    own, others = [], []
    for label, text in rows:
        part = _other_part(label)
        if part:
            others.append((part[0], part[1], label, text))
        else:
            own.append(text)
    return own, others


def _place_part_deductibles(lines, coverages, part_rows):
    """Give each packaged part's deductible row to that part's own line when the proposal has one
    that came out of the same quote and states no deductible itself. What is stated on no line is
    listed on the liability entry as deductibles_left_out, so the screen can say so."""
    by_key = {e["_key"]: e for e in lines}
    had_own = {k: bool(e.get("deductibles")) for k, e in by_key.items()}
    for host_key, others in part_rows:
        host = by_key.get(host_key)
        left = []
        for part_name, part_keys, label, text in others:
            target = None
            for k, e in by_key.items():
                cov = coverages.get(k) if isinstance(coverages.get(k), dict) else {}
                if (_base_line(k) in part_keys and not had_own.get(k)
                        and host_key in (cov.get("embedded_in"), cov.get("carved_from"))):
                    target = e
                    break
            if target is not None:
                target["deductibles"].append(text)
            else:
                left.append(label or part_name)
        if host is not None and left:
            host["deductibles_left_out"] = left


# ---------------------------------------------------------------------------
# Key exclusions (Sep 16 2026, Stefan): the email must call out the same
# high-risk exclusions the proposal highlights in yellow - firearms, assault or
# battery, abuse/molestation, human trafficking, sexual misconduct, sublimited
# underlying coverage, etc. Deterministic, from the coverage's forms list; the
# model is told it may not drop any of them.
# ---------------------------------------------------------------------------
_EXCL_STRIP_RES = (
    re.compile(r"^\s*(total\s+)?exclusion\s*[-\u2013\u2014:]+\s*", re.I),
    re.compile(r"^\s*exclusion\s+of\s+(?!coverage\b)", re.I),
    re.compile(r"^\s*exclusion\s+of\s+", re.I),
    re.compile(r"\s*[-\u2013\u2014:]*\s*exclusion(\s+endorsement)?\s*(\(broad form\))?\s*$", re.I),
    re.compile(r"^\s*exclusion\s*[-\u2013\u2014:]\s*", re.I),
    # "excludes No Coverage for Sublimits..." is a double negative in a client email
    re.compile(r"^\s*no\s+coverage\s+for\s+", re.I),
)
_SMALL_WORDS = {"a", "an", "and", "or", "of", "in", "to", "the", "for", "with", "by", "on", "at"}
# Exclusion titles arrive in capitals, so acronyms cannot be told from words; these stay capitals.
_TOPIC_ACRONYMS = frozenset({
    "TRIA", "EPLI", "EPL", "PFAS", "PFOA", "PFOS", "EIFS", "ERISA", "HNOA", "HNO", "TIV", "ADA", "TCPA",
    "BIPA", "FCRA", "COVID", "COVID-19", "HIV", "NBCR", "CBRN", "CGL", "GL", "ACV", "RCV", "EMF", "UV",
})
_ENDORSEMENT_TAIL_RE = re.compile(r"\s*[-\u2013\u2014:]*\s*\bendorsement\s*$", re.I)
_CG2165_CUT_RE = re.compile(r"pollution\s+exclusion\s+with\s+a\s+building\s+heating,?\s+cooling\s+and\s+dehumidifying\s*$", re.I)
_EXCEPTION_TAIL_RE = re.compile(r"^(.*?)\s+exclusion\s+with\s+(.+?\s+exceptions?)\s*$", re.I)


def _title_topic(t, lead_small=False):
    out = []
    for i, w in enumerate(t.split()):
        lw = w.lower()
        if w.strip("()[]:;,.\"'").upper() in _TOPIC_ACRONYMS:
            out.append(w.upper())
        elif (i > 0 or lead_small) and lw in _SMALL_WORDS:
            out.append(lw)
        elif w.isupper() or w.islower():
            out.append("-".join(part[:1].upper() + part[1:].lower() for part in w.split("-")))
        else:
            out.append(w)
    return " ".join(out)


def _exclusion_topic(desc):
    """'EXCLUSION - ASSAULT OR BATTERY' -> 'Assault or Battery';
    'TOTAL FIREARMS EXCLUSION' -> 'Total Firearms';
    'EXCLUSION OF COVERAGE SUBJECT TO SUBLIMITS OR OTHER REDUCED LIMITS IN
    UNDERLYING INSURANCE' -> 'Coverage Subject to Sublimits or Other Reduced
    Limits in Underlying Insurance';
    'Cannabis Exclusion With Hemp and Lessor Risk Exceptions' ->
    'Cannabis (with Hemp and Lessor Risk exceptions)';
    'No Coverage for Sublimits of Insurance Endorsement' -> 'No Coverage for Sublimits of Insurance'."""
    t = " ".join(str(desc or "").split())
    t = _ENDORSEMENT_TAIL_RE.sub("", t)
    # CG 21 65: a forms list that wraps the title can stop at "... Cooling and Dehumidifying"
    # (Southlake, WG Hotel, Nov 24 2026), which read as a broken sentence in the email.
    if _CG2165_CUT_RE.search(t):
        t += " Equipment Exception and a Hostile Fire Exception"
    tail = ""
    m = _EXCEPTION_TAIL_RE.match(t)
    if m:
        t, tail = m.group(1), m.group(2)
    for rx in _EXCL_STRIP_RES:
        t = rx.sub("", t)
    t = t.strip(" -:\u2013\u2014")
    if not t:
        return ""
    t = _title_topic(t)
    # "Absolute Firearm(S)" (Scottsdale UTS-650, Cherry Hospitality, Dec 22 2026): a plural
    # marker is not a capital
    t = re.sub(r"\((S|ES|IES)\)", lambda x: x.group(0).lower(), t)
    # "... excludes Sublimits" says nothing to an owner; Stefan's own wording for this exclusion
    # is "Coverage Subject to Sublimits ... in Underlying Insurance"
    if re.fullmatch(r"sublimits?(?:\s+of\s+insurance)?", t, re.I):
        t = "Coverage Subject to Sublimits in Underlying Insurance"
    if tail:
        tail = re.sub(r"\bexceptions?\b", lambda x: x.group(0).lower(), _title_topic(tail, lead_small=True),
                      flags=re.I)
        t = f"{t} (with {tail})"
    return t


def _key_exclusions(cov, coverage_key=None):
    """Prose-ready list of the coverage's flagged exclusions, in schedule order,
    de-duplicated. Only rows that are BOTH an exclusion/limitation AND on the
    high-risk keyword list (same line-aware test as the yellow highlight in the
    DOCX: property sublimits are not exclusions)."""
    if not isinstance(cov, dict):
        return []
    seen, out = set(), []
    rows = list(cov.get("forms_endorsements") or [])
    # Some extractions carry a plain-text exclusions array as well.
    for x in (cov.get("exclusions") or cov.get("key_exclusions") or []):
        rows.append(x if isinstance(x, dict) else {"form_number": "", "description": str(x)})
    for f in rows:
        if isinstance(f, dict):
            desc = str(f.get("description") or "")
            fn = str(f.get("form_number") or "")
        else:
            desc, fn = str(f), ""
        if not desc:
            continue
        if not _is_exclusion_form({"description": desc}):
            continue
        if not _is_high_risk_exclusion(f"{fn} {desc}", coverage_key):
            continue
        topic = _exclusion_topic(desc)
        k = topic.lower()
        if topic and k not in seen:
            seen.add(k)
            out.append(topic)
    return out


_SUBLIMIT_LIMIT_RE = re.compile(r"assault|battery|abuse|molestation|trafficking|liquor|firearm", re.I)
_OCCURRENCE_RE = re.compile(r"each\s+occurrence|per\s+occurrence|occurrence\s+limit", re.I)


def _each_occurrence(cov):
    """The policy's each-occurrence limit as a number, 0 when the limits do not state one."""
    for lim in (cov.get("limits") or []):
        if isinstance(lim, dict):
            desc = str(lim.get("description") or "")
            if _OCCURRENCE_RE.search(desc) and not _SUBLIMIT_LIMIT_RE.search(desc):
                amt = _num(lim.get("limit") or lim.get("amount"))
                if amt:
                    return amt
    return 0.0


def _underlying_sublimits(coverages):
    """GL / liquor limits that are sublimited (A&B $300K etc.) - the excess
    'sublimits or reduced limits' exclusion bites exactly here.

    Dec 22 2026 review: the extraction puts "Assault and Battery - Each Event" in the coverage's
    `limits` (the Coverage Limits table), which this never read, so the sentence was left out for
    those quotes. A row from `limits` counts only when its amount is below the policy's
    each-occurrence limit; a coverage written at the full limit is not a sublimit."""
    out, seen = [], set()
    for key, cov in (coverages or {}).items():
        if not isinstance(cov, dict) or not (key.startswith("general_liability") or key.startswith("liquor")):
            continue
        if cov.get("optional"):
            continue                                   # an option that is not in the program
        occ = _each_occurrence(cov)
        rows = [(lim, False) for lim in (cov.get("coverage_limits") or []) + (cov.get("additional_coverages") or [])]
        rows += [(lim, True) for lim in (cov.get("limits") or [])]
        for lim, below_occurrence in rows:
            if not isinstance(lim, dict):
                continue
            desc = str(lim.get("description") or "").strip()
            amt = str(lim.get("limit") or lim.get("amount") or "").strip()
            if not (desc and amt and "$" in amt and _SUBLIMIT_LIMIT_RE.search(desc)):
                continue
            if below_occurrence and not (occ and 0 < _num(amt) < occ):
                continue
            label = re.sub(r"\s*[-\u2013\u2014]\s*(each occurrence|aggregate|per occurrence|each event|each act|"
                           r"each claim|each common cause).*$", "", desc, flags=re.I)
            k = label.lower()
            if k not in seen:
                seen.add(k)
                out.append(f"{amt} {label} limit")
    return out


# ---------------------------------------------------------------------------
# Exclusions Stefan states in his highlights (Cherry Hospitality, Dec 22 2026: "The umbrella
# excludes assault & battery, abuse and human trafficking"). The exclusion bullets are built
# from the forms list, and the bullet the model wrote from his sentence was replaced by them,
# so an exclusion the forms list does not name (assault & battery there) never reached the
# email. A sentence that names a line of coverage and says it excludes something now adds the
# missing topics to that line's bullet.
# ---------------------------------------------------------------------------
_STATED_TOPICS = (
    ("Assault & Battery", re.compile(r"assault\s*(?:&|and|or|and/or|/)\s*battery|\ba\s*&\s*b\b|\bassault\b", re.I)),
    ("Abuse & Molestation", re.compile(r"\babuse\b|molestation", re.I)),
    ("Human Trafficking", re.compile(r"trafficking", re.I)),
    ("Firearms", re.compile(r"firearms?|\bguns?\b|\bweapons?\b", re.I)),
    ("Sexual Misconduct", re.compile(r"sexual\s+misconduct", re.I)),
    ("Liquor Liability", re.compile(r"\bliquor\b", re.I)),
    ("Communicable Disease", re.compile(r"communicable\s+disease", re.I)),
    ("Cannabis", re.compile(r"cannabis|marijuana", re.I)),
    ("Bed Bugs", re.compile(r"bed\s?bugs?", re.I)),
    ("Total Pollution", re.compile(r"pollution", re.I)),
)
_STATED_LINES = (                      # first match wins: "umbrella liability" is the umbrella
    (re.compile(r"umbrella|\bexcess\b", re.I), lambda name: _is_tower_line(name)),
    (re.compile(r"\bproperty\b", re.I), lambda name: name.lower().startswith("property")),
    (re.compile(r"\bliquor\s+(?:liability\s+)?policy\b", re.I), lambda name: name.lower().startswith("liquor")),
    (re.compile(r"general\s+liability|\bgl\b|\bliability\b", re.I), lambda name: name.lower().startswith("general liability")),
)
_NOT_EXCLUDED_RE = re.compile(
    r"\b(?:not|no\s+longer|never|doesn['\u2019]?t|does\s+not|isn['\u2019]?t|aren['\u2019]?t|without|removed?|deleted?|bought\s+back)\b"
    r"[^.;]{0,40}\bexclu|\bno\s+[^.;]{0,30}\bexclusions?\b", re.I)
_PASSIVE_EXCL_RE = re.compile(r"^(.*?)\b(?:is|are|remains?|stays?|was|were)\s+(?:still\s+|also\s+|now\s+)?excluded\b", re.I)
_ACTIVE_EXCL_RE = re.compile(r"\bexclud(?:es|e|ing)\b|\bexclusions?\s+(?:for|of|on)\b", re.I)
_CLAUSE_END_RE = re.compile(r"\b(?:but|however|although|though|so\s+we|we\s|i\s|which|unless|except)\b", re.I)


def stated_exclusions(highlights, line_names):
    """{line name: [topic, ...]} for the exclusions Stefan's highlights state for a line of
    coverage that is in the proposal. Only sentences that name the line; a sentence that says
    something is not excluded, or that names no line, is left to the model's wording."""
    out = {}
    for sentence in re.split(r"(?<=[.!?;])\s+|\n+", str(highlights or "")):
        sentence = " ".join(sentence.split())
        if not sentence or _NOT_EXCLUDED_RE.search(sentence):
            continue
        passive = _PASSIVE_EXCL_RE.match(sentence)
        active = _ACTIVE_EXCL_RE.search(sentence)
        if passive:
            clause = passive.group(1)
        elif active:
            clause = sentence[active.end():]
            cut = _CLAUSE_END_RE.search(clause)
            clause = clause[:cut.start()] if cut else clause
        else:
            continue
        subject = sentence[:active.start()] if (active and not passive) else sentence
        line = None
        for rx, belongs in _STATED_LINES:
            if rx.search(subject):
                line = next((n for n in line_names if belongs(n)), None)
                break
        if not line:
            continue
        for topic, rx in _STATED_TOPICS:
            if rx.search(clause) and topic not in out.setdefault(line, []):
                out[line].append(topic)
    return {k: v for k, v in out.items() if v}


def _add_stated_exclusions(lines, highlights):
    """Add each stated topic the line's forms-list exclusions do not already cover."""
    stated = stated_exclusions(highlights, [e["coverage"] for e in lines])
    for e in lines:
        added = []
        for topic in stated.get(e["coverage"], []):
            rx = dict(_STATED_TOPICS)[topic]
            if not any(rx.search(str(x)) for x in e.get("key_exclusions") or []):
                e.setdefault("key_exclusions", []).append(topic)
                added.append(topic)
        if added:
            e["stated_exclusions"] = added


def _key_limit(cov):
    """Pick the one limit worth putting in front of an owner."""
    if not isinstance(cov, dict):
        return ""
    tiv = _num(cov.get("tiv"))
    if tiv:
        return fmt_currency_cents(tiv).replace(".00", "") + " TIV"

    limits = cov.get("limits") or []
    if isinstance(limits, list) and limits:
        pairs = []
        for item in limits:
            if isinstance(item, dict):
                desc = str(item.get("description") or item.get("coverage") or "").strip()
                amt = str(item.get("limit") or item.get("amount") or "").strip()
                if desc and amt:
                    pairs.append((desc, amt))
        for hint in _KEY_LIMIT_HINTS:
            for desc, amt in pairs:
                if hint in desc.lower():
                    return amt
        if pairs:
            return pairs[0][1]
    return ""



# Stefan's presentation order for coverage lines. Anything unlisted sorts after,
# keeping its relative order. Property first, casualty next, ancillary last.
_LINE_ORDER = [
    "property", "property_alt_1", "property_alt_2",
    "excess_property", "excess_property_2",
    "general_liability", "general_liability_alt_1", "general_liability_alt_2",
    "liquor_liability", "excess_liquor_liability", "innkeepers",
    "umbrella", "umbrella_alt_1", "umbrella_alt_2", "umbrella_alt_3",
    "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4",
    "excess_liability", "excess",
    "commercial_auto",
    "workers_comp", "workers_compensation", "workers_compensation_alt_1",
    "epli",
    "cyber", "cyber_alt_1",
    "crime",
    "equipment_breakdown",
    "inland_marine",
    "flood", "wind", "earthquake",
    "terrorism",
    "environmental",
]


# Trailing corporate boilerplate an owner does not need to read. Stripped
# iteratively so "Starr Surplus Lines Insurance Company" -> "Starr Surplus Lines"
# while "Berkley Specialty" keeps the word that actually identifies the paper.
_CARRIER_TAIL = {
    "company", "companies", "co", "co.", "corporation", "corp", "corp.",
    "incorporated", "inc", "inc.", "insurance", "ins", "ins.", "insco",
    "group", "ltd", "ltd.", "llc", "plc", "syndicate", "syndicates",
}


def _short_carrier(name):
    """Conversational carrier name for a client email."""
    n = (name or "").strip().rstrip(".,")
    if not n:
        return ""
    if "lloyd" in n.lower():
        return "Lloyd's"
    words = n.split()
    while len(words) > 1 and words[-1].lower().strip(".,") in _CARRIER_TAIL:
        words.pop()
    if words and words[0].lower() == "the" and len(words) > 1:
        words.pop(0)
    out = " ".join(words).rstrip(".,")
    return out if len(out) > 1 else n


def _email_label(key, label):
    """Prose-friendly line name. COVERAGE_LABELS stays a mirror of the Premium
    Summary page for parity; an email should not read "Umbrella / Excess 1"."""
    out = re.sub(r"\s+1$", "", label)          # only layer, drop the ordinal
    out = out.replace(" / ", "/")              # Terrorism/TRIA, Umbrella/Excess
    return out


def _line_rank(key):
    try:
        return _LINE_ORDER.index(key)
    except ValueError:
        pass
    # An extra quote of a line the order does not list (property_alt_3, liquor_liability_alt_1)
    # sits right after that line's last listed entry, as on the Premium Summary page.
    _m = re.fullmatch(r"([a-z][a-z0-9_]*?)_alt_(\d+)", str(key or ""))
    if _m:
        _fam = [i for i, k in enumerate(_LINE_ORDER)
                if k == _m.group(1) or k.startswith(_m.group(1) + "_alt_")]
        if _fam:
            return max(_fam) + min(int(_m.group(2)), 99) / 100.0
    return len(_LINE_ORDER)

def _norm_addr(loc):
    """Normalized address key so a hotel and its signs are not counted as separate sites."""
    parts = [
        str(loc.get("address") or "").strip().lower(),
        str(loc.get("city") or "").strip().lower(),
        str(loc.get("state") or "").strip().lower(),
    ]
    key = " ".join(p for p in parts if p)
    return " ".join(key.split())


def _location_summary(data):
    """Distinct physical locations and total insured value.

    Counts unique addresses, not schedule rows: a property schedule routinely
    carries separate rows for a building and its signs at the same address, and
    telling an owner they have three locations when they have one hotel is wrong.
    """
    locs = data.get("locations") or []
    keys = set()
    tiv_total = 0.0
    for loc in locs:
        if not isinstance(loc, dict):
            continue
        k = _norm_addr(loc)
        if k:
            keys.add(k)
        tiv_total += _num(loc.get("tiv"))

    count = len(keys) if keys else len(locs)

    if not tiv_total:
        for cov in (data.get("coverages") or {}).values():
            if isinstance(cov, dict):
                tiv_total = max(tiv_total, _num(cov.get("tiv")))
    return count, tiv_total


_ENTITY_SUFFIX_RE = re.compile(
    r"[,]?\s+\b(LLC|L\.L\.C|LLLP|LLP|LP|INC|INCORPORATED|CORP|CORPORATION|CO|COMPANY|LTD|LIMITED|PLLC)\b\.?$",
    re.I)


def _corporate_short(name):
    """'Harp Hotels Inc' -> 'Harp Hotels'; 'Vista Lodging LLC DBA Courtyard' -> 'Vista Lodging'."""
    n = " ".join(str(name or "").split())
    n = re.split(r"\s+(?:d/?b/?a|dba)\s+", n, flags=re.I)[0]
    prev = None
    while n and prev != n:
        prev = n
        n = _ENTITY_SUFFIX_RE.sub("", n).strip(" ,")
    return n


def _dba_of(client):
    dba = " ".join(str(client.get("dba") or "").split())
    if not dba:
        parts = re.split(r"\s+(?:d/?b/?a|dba)\s+", " ".join(str(client.get("named_insured") or "").split()),
                         maxsplit=1, flags=re.I)
        if len(parts) == 2:
            dba = parts[1]
    return dba


def email_subject(corporate, dba, has_expiring):
    """Subject Stefan wants (Nov 4 2026): corporate name first, then the hotel -
    'Harp Hotels - Holiday Inn Express Renewal Proposal'."""
    corporate, dba = (corporate or "").strip(), (dba or "").strip()
    if corporate and dba and corporate.lower() != dba.lower():
        head = f"{corporate} - {dba}"
    else:
        head = corporate or dba or "Hotel"
    return f"{head} {'Renewal Proposal' if has_expiring else 'Insurance Proposal'}"


def _join_items(items):
    items = [i for i in items if i]
    if len(items) <= 1:
        return "".join(items)
    if len(items) == 2:
        return f"{items[0]} and {items[1]}"
    return ", ".join(items[:-1]) + ", and " + items[-1]


def _is_excess_line(name):
    low = str(name or "").lower()
    return low.startswith(("umbrella", "excess", "2nd excess", "3rd excess", "4th excess")) and "property" not in low


def _is_tower_line(name):
    """An umbrella / excess layer over the General Liability, not the excess liquor policy."""
    return _is_excess_line(name) and "liquor" not in str(name or "").lower()


def _names_sublimit(exclusions):
    return any("sublimit" in str(x).lower() or "reduced limit" in str(x).lower() for x in exclusions or [])


def exclusion_bullets(ctx):
    """One bullet per line of coverage that states its key exclusions (Nov 4 2026, Stefan: keep
    the umbrella exclusions separate from the liability ones). Deterministic, so nothing is
    dropped or merged.

    Nov 24 2026, Stefan (WG Hotel, five lines with exclusions): "need to reduce all the please".
    Every bullet opened "Please note the ...". Each now opens with the line itself, the way he
    rewrote them: "Property policy excludes ...", "Umbrella/Excess excludes ...".

    The sublimit sentence goes with the umbrella / excess layer that carries the sublimit
    exclusion (else the first such layer), never with the excess liquor policy."""
    out, note_at, first_tower = [], None, None
    for c in ctx.get("coverages") or []:
        ex = c.get("key_exclusions") or []
        if not ex:
            continue
        line = c.get("coverage") or "This"
        subject = line if _is_excess_line(line) else f"{line} policy"
        if _is_tower_line(line):
            if first_tower is None:
                first_tower = len(out)
            if note_at is None and _names_sublimit(ex):
                note_at = len(out)
        out.append(f"{subject[:1].upper()}{subject[1:]} excludes {_join_items(ex)}.")
    at = note_at if note_at is not None else first_tower
    if ctx.get("sublimit_note") and at is not None:
        out[at] += " " + ctx["sublimit_note"]
    return out


# A lead-in the model may still write, on any line ("Please note the roof ...", "- Please be
# advised that ..."). The point is stated without it.
_PLEASE_LEAD_RE = re.compile(
    r"^(\s*(?:[-\u2022*]\s+)?)please\s+(?:note|be\s+advised|be\s+aware)(?:\s+that)?\s*[,:]?\s+(\S)", re.I)


def drop_please_lead(body):
    """'- Please note the roof is 2019' -> '- The roof is 2019'."""
    out = []
    for ln in (body or "").split("\n"):
        m = _PLEASE_LEAD_RE.match(ln)
        if m:
            ln = m.group(1) + m.group(2).upper() + ln[m.end():]
        out.append(ln)
    return "\n".join(out)


_EXCL_BULLET_RE = re.compile(r"\bexcludes?\b|\bexclusions?\b", re.I)
# Never taken out: the optional-coverages bullet and anything stating a deductible (a merged
# bullet is left in place rather than lose a figure; the exclusions then appear twice, not never).
_KEEP_BULLET_RE = re.compile(r"recommended but not included|supplemental applications|deductible", re.I)


# A bullet that mentions an exclusion and says something more is Stefan's highlight, not a list
# of exclusions ("The policy excludes firearms, but an optional Active Assailant policy picks up
# that exposure"). It used to be taken out with the lists, and the highlight was lost.
_SAYS_MORE_RE = re.compile(
    r"\b(?:but|however|although|so\s+we|we\s+(?:have\s+|also\s+)?(?:included|added|quoted)|optional|option|options"
    r"|pick(?:s|ed)?\s+up|to\s+address|addresses|as\s+it\s+was|like\s+the\s+expiring|same\s+as|available|instead"
    r"|expiring)\b", re.I)


def _is_exclusion_line(st):
    """True for a line the model wrote to list exclusions: a bullet that says excludes /
    exclusions and nothing more, or any line that opens 'Please note ... exclud...' (it may
    still write one). These are replaced by the bullets built from the forms list."""
    is_bullet = st[:1] in ("-", "\u2022", "*")
    t = st.lstrip("-\u2022* ").strip()
    if not t or _KEEP_BULLET_RE.search(t):
        return False
    if t.lower().startswith("please note") and "exclud" in t.lower():
        return True
    return is_bullet and bool(_EXCL_BULLET_RE.search(t)) and not _SAYS_MORE_RE.search(t)


# ---------------------------------------------------------------------------
# Clean text for pasting into Outlook (Stefan, Dec 22 2026: "format for copy paste is
# important to keep it clean looking"). Whatever the model returns, the body leaves here as:
# one paragraph per line, one blank line between paragraphs, bullets as "- " with no blank
# lines between them, single spaces, no markdown, no odd characters, whole dollars without .00.
# ---------------------------------------------------------------------------
_ZERO_CENTS_RE = re.compile(r"(\$\s?\d{1,3}(?:,\d{3})+|\$\s?\d+)\.00(?!\d)")
_BULLET_RE = re.compile(r"^\s*(?:[-\u2022\u00b7\u25aa\u25cf\u2023\u2043*\u2013\u2014]|\d{1,2}[.)])\s+(?=\S)")
_INVISIBLE_RE = re.compile(r"[\u200b\u200c\u200d\u2060\ufeff]")


def _whole_dollars(text):
    """$62,812.00 -> $62,812; $44,696.70 keeps its cents."""
    return _ZERO_CENTS_RE.sub(r"\1", text or "")


def clean_for_paste(body):
    text = (body or "").replace("\r\n", "\n").replace("\r", "\n")
    text = _INVISIBLE_RE.sub("", text).replace("\u00a0", " ").replace("\u202f", " ").replace("\t", " ")
    lines = []
    for ln in text.split("\n"):
        is_bullet = bool(_BULLET_RE.match(ln))
        ln = _BULLET_RE.sub("", ln) if is_bullet else re.sub(r"^\s*#{1,6}\s+", "", ln)
        ln = re.sub(r"\*\*(.+?)\*\*|__(.+?)__", lambda m: m.group(1) or m.group(2), ln)     # bold
        ln = ln.replace("`", "")
        ln = re.sub(r"(?<=\d)\s*[\u2013\u2014]\s*(?=\d)", "-", ln)                         # 2019–2021
        ln = re.sub(r"\s*[\u2013\u2014]\s*", " - ", ln)                                     # no long dashes
        ln = " ".join(ln.split())
        lines.append(("- " + ln) if (is_bullet and ln) else ln)
    out = []
    for i, ln in enumerate(lines):
        if not ln:
            prev = next((x for x in reversed(out) if x), "")
            nxt = next((x for x in lines[i + 1:] if x), "")
            if not out or not out[-1]:
                continue                                # leading or repeated blank line
            if nxt.startswith("- ") and (prev.startswith("- ") or prev.endswith(":")):
                continue                                # inside the list, or between its lead-in and it
            out.append("")
            continue
        if out and out[-1]:
            prev = out[-1]
            if prev.startswith("- ") and not ln.startswith("- "):
                if ln[:1].islower():
                    out[-1] = prev + " " + ln           # a bullet the model wrapped onto a second line
                    continue
                out.append("")                          # the list has ended
            elif not prev.startswith("- ") and not ln.startswith("- "):
                out.append("")                          # two paragraphs run together
            elif ln.startswith("- ") and not prev.startswith("- ") and not prev.endswith(":"):
                out.append("")                          # a list that follows a paragraph
        out.append(ln)
    while out and not out[-1]:
        out.pop()
    return _whole_dollars("\n".join(out))


def apply_exclusion_bullets(body, bullets):
    """Put the deterministic exclusion bullets in the body: replace whatever exclusion
    bullet(s) the model wrote, else add them before the optional-coverages bullet."""
    if not bullets:
        return body
    lines = (body or "").split("\n")
    kept, pos = [], None
    for ln in lines:
        if _is_exclusion_line(ln.strip()):
            if pos is None:
                pos = len(kept)
            continue
        kept.append(ln)
    new = ["- " + b for b in bullets]
    if pos is None:
        pos = next((i for i, ln in enumerate(kept) if "recommended but not included" in ln.lower()), None)
    if pos is None:
        bullet_idx = [i for i, ln in enumerate(kept) if ln.strip()[:1] in ("-", "\u2022", "*")]
        if bullet_idx:
            pos = bullet_idx[-1] + 1
    if pos is None:
        close = next((i for i, ln in enumerate(kept) if ln.strip().lower().startswith("let me know")), len(kept))
        new = ["The key points are:"] + new + [""]
        pos = close
    return "\n".join(kept[:pos] + new + kept[pos:])


# Title-case spellings the model (or a quote) produces for acronyms; none is an English word or a name.
_ACRONYM_FIXES = ("TRIA", "EPLI", "TIV", "HNOA", "PFAS", "EIFS", "ERISA", "TCPA", "BIPA")


def _fix_acronyms(text):
    text = text or ""
    for right in _ACRONYM_FIXES:
        text = re.sub(rf"\b{right[0] + right[1:].lower()}\b", right, text)
    return text


def build_email_context(data, answers=None):
    """Deterministic facts for the email. No AI, no rounding surprises."""
    data = data or {}
    answers = answers or {}
    expiring_carriers = answers.get("expiring_carriers") or {}
    client = data.get("client_info") or {}
    coverages = data.get("coverages") or {}
    expiring = data.get("expiring_premiums") or {}
    expiring_details = data.get("expiring_details") or {}
    has_expiring = bool(expiring or expiring_details)

    lines, optional_lines = [], []
    part_rows = []          # (liability line, deductible rows of other coverage parts in its table)
    total_proposed = 0.0
    total_expiring = 0.0
    # "Remove carrier names" is ticked for this proposal (carrier_names.py): the email names no
    # carrier either, proposed or expiring.
    _no_names = carrier_names.active()

    for key, cov in coverages.items():
        if not isinstance(cov, dict):
            continue
        label = COVERAGE_LABELS.get(key, key.replace("_", " ").title())
        # a second property / GL policy is named by its carrier, as on the Premium Summary page
        _alt_m = re.fullmatch(r"(property|general_liability)_alt_([12])", key)
        if _alt_m:
            label = _alt_label(coverages, key, COVERAGE_LABELS[_alt_m.group(1)], int(_alt_m.group(2)) + 1)
        elif key not in COVERAGE_LABELS:
            # any other extra quote of a line (4th property quote, 2nd liquor quote): same name
            # as its Premium Summary row, e.g. "Property (Lexington)"
            _x_m = re.fullmatch(r"([a-z][a-z0-9_]*?)_alt_(\d+)", key)
            if _x_m:
                _x_base, _x_n = _x_m.group(1), int(_x_m.group(2))
                if _x_base == "umbrella":
                    label = f"Umbrella / Excess {_x_n + 1}"
                else:
                    label = _alt_label(coverages, key,
                                       COVERAGE_LABELS.get(_x_base) or _x_base.replace("_", " ").title(),
                                       _x_n + 1)
        proposed = _num(cov.get("total_premium")) or _num(cov.get("premium"))
        exp = _expiring_for(key, expiring, expiring_details) if has_expiring else 0.0
        # a General Liability bullet states its own deductible, not those of the other coverage
        # parts printed in the same table (see _PART_DEDUCTIBLES)
        _own_deductibles, _part_deductibles = _line_deductibles(key, cov)

        entry = {
            "_rank": _line_rank(key),
            "_key": key,
            "_proposed": proposed,
            "coverage": _email_label(key, label),
            "carrier": "" if _no_names else
                       (_proper_case(_short_carrier(_clean_carrier_name(cov.get("carrier", "")))) or "TBD"),
            "key_limit": _key_limit(cov),
            "deductibles": _own_deductibles,
            "key_exclusions": _key_exclusions(cov, key),
            "expiring_carrier": "" if _no_names else _proper_case(_short_carrier(expiring_carriers.get(key) or "")),
            "proposed_premium": fmt_currency_cents(proposed) if proposed else "",
            "expiring_premium": fmt_currency_cents(exp) if exp else "",
            "dollar_change": "",
            "pct_change": "",
            "direction": "n/a",
        }
        if proposed and exp:
            delta = proposed - exp
            entry["dollar_change"] = _fmt_delta(delta)
            entry["pct_change"] = f"{(delta / exp * 100):+.1f}%"
            entry["direction"] = "increase" if delta > 0 else ("decrease" if delta < 0 else "flat")

        if cov.get("optional"):
            optional_lines.append(entry)
            if _part_deductibles:
                entry["deductibles_left_out"] = [label or part for part, _, label, _ in _part_deductibles]
        else:
            lines.append(entry)
            total_proposed += proposed
            total_expiring += exp
            if _part_deductibles:
                part_rows.append((key, _part_deductibles))

    totals = {
        "proposed": fmt_currency_cents(total_proposed) if total_proposed else "",
        "expiring": fmt_currency_cents(total_expiring) if total_expiring else "",
        "dollar_change": "",
        "pct_change": "",
        "direction": "n/a",
    }
    if total_proposed and total_expiring:
        delta = total_proposed - total_expiring
        totals["dollar_change"] = _fmt_delta(delta)
        totals["pct_change"] = f"{(delta / total_expiring * 100):+.1f}%"
        totals["direction"] = "increase" if delta > 0 else ("decrease" if delta < 0 else "flat")

    lines.sort(key=lambda e: e["_rank"])
    optional_lines.sort(key=lambda e: e["_rank"])
    _place_part_deductibles(lines, coverages, part_rows)

    not_quoted = [c["coverage"] for c in optional_lines if not c["proposed_premium"]]
    optional_lines = [c for c in optional_lines if c["proposed_premium"]]

    # Exclusions Stefan states in his highlights join that line's bullet (see stated_exclusions)
    _add_stated_exclusions(lines, answers.get("highlights"))

    # An optional quote that is another quote of a line already in the proposal (General
    # Liability Option 2 beside General Liability) is an alternative to that line, not an extra
    # coverage: the email gives its premium against the proposed line and does not call it
    # recommended (Cherry Hospitality, Dec 22 2026: "I have an option to include these coverage
    # but it's a lot more premium" came out as "I recommend ...").
    _included = {e["_key"]: e for e in lines}
    for o in optional_lines:
        _am = re.fullmatch(r"([a-z][a-z0-9_]*?)_alt_(\d+)", o["_key"])
        _base = _included.get(_am.group(1)) if _am else None
        if _base and _base["_proposed"] and o["_proposed"]:
            _diff = o["_proposed"] - _base["_proposed"]
            o["alternative_to"] = _base["coverage"]
            o["base_premium"] = _base["proposed_premium"]
            o["premium_difference"] = (f"{fmt_currency_cents(abs(_diff))} {'more' if _diff > 0 else 'less'}"
                                       if abs(_diff) >= 0.005 else "the same premium")
            continue
        # An optional excess layer beside a proposed umbrella is an excess option, not an extra
        # coverage. The data does not say whether it would replace the umbrella or sit above it
        # (on Cherry the "2nd Excess Layer" was a second umbrella quote), so the email follows
        # Stefan's highlights on that and otherwise calls it an optional excess quote.
        _tower = next((e for e in lines if _is_tower_line(e["coverage"]) and e["_proposed"]), None)
        if _tower and o["_key"].startswith(("umbrella", "excess_liability")) or (_tower and o["_key"] == "excess"):
            o["excess_option_beside"] = _tower["coverage"]
            o["base_premium"] = _tower["proposed_premium"]

    _loc_count, _tiv = _location_summary(data)

    # The intro names the hotel, not the legal entity: "AC Hotel Orlando", not
    # "AC Orlando Hospitality LLC". DBA wins; otherwise strip the entity suffix.
    _hotel = (client.get("dba") or "").strip()
    if not _hotel:
        _hotel = re.sub(
            r"[,]?\s+\b(LLC|L\.L\.C\.|LLLP|LLP|LP|INC|INC\.|CORP|CORPORATION|CO|COMPANY|LTD)\b\.?$",
            "", (client.get("named_insured") or "").strip(), flags=re.I).strip()
    # Never shout at a client: quotes carry names in capitals, the email does not
    # (Stefan, Oct 6 2026).
    _hotel = _proper_case(_hotel)

    # Excess "sublimits / reduced limits in underlying" exclusion + a sublimited
    # GL coverage (Limited A&B $300K...) = the excess does not sit over that
    # coverage at all. State it plainly; owners assume the umbrella follows.
    _sublimit_note = ""
    _umb_has_sublimit_excl = any(
        _names_sublimit(e.get("key_exclusions"))
        for e in lines if _is_tower_line(e["coverage"])   # not the excess liquor policy: its underlying is not the GL
    )
    if _umb_has_sublimit_excl:
        _subs = _underlying_sublimits(coverages)
        if _subs:
            _sublimit_note = ("Because the excess policy excludes coverage that is sublimited in the underlying "
                              "policy, the excess limit does not apply above the " + "; ".join(_subs) +
                              " in the General Liability policy.")

    _corp = _proper_case(_corporate_short(client.get("named_insured") or ""))
    _dba = _proper_case(_dba_of(client))

    team = data.get("service_team") or {}
    ctx = {
        "sublimit_note": _sublimit_note,
        "contact_first_name": (answers.get("contact_first_name") or "").strip(),
        "highlights": (answers.get("highlights") or "").strip(),
        "signoff": (answers.get("signoff") or "").strip(),
        "not_quoted": not_quoted,
        "hotel_name": _hotel or _proper_case(client.get("named_insured") or "") or "the account",
        "named_insured": _proper_case(client.get("named_insured") or client.get("dba") or "") or "the insured",
        "dba": _proper_case(client.get("dba") or ""),
        "effective_date": client.get("effective_date") or "",
        "location_count": _loc_count,
        "total_tiv": fmt_currency_cents(_tiv).replace(".00", "") if _tiv else "",
        "has_expiring": has_expiring,
        "coverages": lines,
        "optional_coverages": optional_lines,
        "totals": totals,
        "service_team": team,
        "corporate_name": _corp,
        "subject": email_subject(_corp, _dba or (_hotel if _hotel.lower() != _corp.lower() else ""), has_expiring),
    }
    if _no_names:
        ctx["carrier_names_withheld"] = True
        _names = carrier_names.Names(data)
        # "keep": short names that are also a location or insured name on this account, or an
        # ordinary word; they stay where they stand alone, as on the proposal
        ctx["withheld_names"] = {"carriers": _names.carriers, "extras": _names.extras,
                                 "keep": [k["name"] for k in _names.kept]}
    ctx["exclusion_bullets"] = exclusion_bullets(ctx)
    return ctx


_CARRIER_SENTENCE_RE = re.compile(r"^\s*(?:the\s+)?proposed\s+carriers?\s+(?:is|are)\b", re.I)


def withhold_carriers(body, ctx):
    """The email without carrier names, for a proposal generated with "remove carrier names"
    ticked: the "Proposed carriers are ..." paragraph goes, and any carrier still named in a
    sentence becomes "the carrier" (carrier_names.scrub, the same rules as the proposal)."""
    w = ctx.get("withheld_names") or {}
    names = carrier_names.Names(
        carriers=w.get("carriers") or [], extras=w.get("extras") or [],
        account=" \n ".join([str(ctx.get(k) or "") for k in ("hotel_name", "named_insured", "dba", "corporate_name")]
                             + list(w.get("keep") or [])))
    out, skip_blank = [], False
    for ln in (body or "").split("\n"):
        if _CARRIER_SENTENCE_RE.match(ln):
            skip_blank = True                      # and the empty line that followed it
            continue
        if skip_blank and not ln.strip():
            skip_blank = False
            continue
        skip_blank = False
        out.append(carrier_names.scrub(ln, names) if ln.strip() else ln)
    return "\n".join(out)


_SYSTEM_PROMPT = """You write short renewal emails for Stefan Burkey, Hotel Franchise Practice Leader at HUB International, to the hotel owner or operator.

House style. Match this shape closely:

Hi Ajit,

Attached, is the finalized proposal for AC Hotel Orlando with a $87,053.27 decrease, or 30.7%, with $34,605,417 in total insured value.

Proposed carriers are Starr Surplus Lines Insurance Company for Property, Berkley Specialty Insurance Company for General Liability, StarStone National Insurance Company for Umbrella/Excess, Travelers for Equipment Breakdown, and Evanston Insurance Company for Terrorism/TRIA.

The key points are:
- Property includes a $10,000 property damage deductible, $10,000 time element deductible, $25,000 water damage deductible, $50,000 wind deductible, and 3% named windstorm subject to a $100,000 minimum per occurrence.
- Equipment Breakdown carries a $25,000 combined deductible with $4,000 property damage and 24 hours business income.
- General Liability policy excludes Human Trafficking and Total Pollution.
- Umbrella/Excess excludes Assault or Battery, Total Firearms, Sexual Misconduct, and Coverage Subject to Sublimits or Other Reduced Limits in Underlying Insurance. Because the excess excludes coverage that is sublimited underneath, the excess limit does not apply above the $300,000 Limited Assault and Battery limit in the General Liability policy.
- Crime and Cyber are recommended but not included in the total premium; Cyber was quoted separately at $3,476.42. Supplemental applications may be needed to finalize quotes for the optional coverages.

Let me know if you would like to walk through the proposal next week or if you have any questions.

Enjoy your weekend.

Stefan

Structure, in this order:
1. Greeting by contact first name. If no name is given, skip the greeting line entirely.
2. One sentence: "Attached, is the finalized proposal for <hotel name>" plus the dollar and percent change and the total insured value. Use the HOTEL NAME you are given, never the legal entity. Mention the number of locations only when it is more than one.
3. One sentence listing proposed carriers: "Proposed carriers are <carrier> for <line>, <carrier> for <line>, and <carrier> for <line>." Keep the lines in EXACTLY the order the facts give them - they are already sorted Property, General Liability, Umbrella, Auto, Workers Compensation, EPLI, Cyber, then ancillary. Do not alphabetize and do not regroup.
4. "The key points are:" followed by short bullets. One bullet per line of coverage that actually has deductibles or terms worth stating, in the same line order. Then the KEY EXCLUSION BULLETS from the facts, copied exactly as written, one bullet per line of coverage (the General Liability exclusions and the Umbrella/Excess exclusions are separate bullets, never merged into one). These bullets are mandatory whenever they are given; they are the client's notice of what the program does not cover and they may never be shortened, softened, merged, or left out. A final bullet listing the coverages that are recommended but not included in the total premium (name each one; include a separately quoted premium where one exists), closing with the sentence "Supplemental applications may be needed to finalize quotes for the optional coverages." Skip the whole section if there is nothing substantive.
5. Offer to walk through it.
6. Sign-off flavor if one was given, then "Stefan" on its own line.

Rules:
- Bullets are ONLY for the key points section. Everything else is flowing sentences.
- Never restate every coverage line with its own premium. The proposal document does that.
- Name the proposed carrier. If NO expiring carrier is given for a line, say nothing about moving, switching, or renewing carriers. Only when an expiring carrier is actually given may you say the account is moving from that carrier to the proposed one, or that the incumbent held or improved the program if they match.
- Use the carrier names exactly as given. They are already shortened for a client email; never expand them back to full legal names.
- Never invent numbers, carriers, limits, deductibles, or dates. Use only what you are given. Omit rather than guess.
- Every key exclusion in the facts must appear in the email, using the exclusion names exactly as given. Never summarize them as "standard exclusions" or "certain exclusions".
- No em dashes. No emoji. No markdown bold or headers. Plain text for Outlook.
- Never write a name, carrier, coverage or any other word in all capitals. Hotel and carrier names are given in normal case; keep them that way. Acronyms stay as given: TRIA, EPLI, TIV, HNOA.
- Never write "Please note", "Please be advised" or "Please be aware", and never open a sentence or bullet with "Please". State each point directly: "Property policy excludes ...", not "Please note the Property policy excludes ...". Use the word "please" only where Stefan's highlights or instruction use it.
- Warm and direct. No "I hope this email finds you well." No corporate padding. Keep the whole email under about 200 words; the key exclusion bullets do not count toward that.
- State each exclusion once. The KEY EXCLUSION BULLETS already list them, so never repeat an exclusion inside a deductible bullet or anywhere else. When a highlight says something more about one (it was also excluded on the expiring policy, or a coverage was added to pick up the exposure), give that its own short bullet right after the exclusion bullets, without listing the exclusions again.
- Highlights are Stefan's own words to this client. Keep what they mean and how strongly they say it: an option he says he has is available, not recommended; a premium he calls a lot more is a lot more. Where he describes an optional or alternative quote differently from its label in the facts ("the umbrella" for "2nd Excess Layer"), use his description. Never add a recommendation, a reason or a benefit he did not give.
- The email is pasted into Outlook as plain text, so keep it clean: every bullet starts with a hyphen and one space and stays on one line; no blank line between bullets; exactly one blank line between paragraphs; no indentation, tabs, numbering, sub-bullets, bold, italics, headings or tables; single spaces only. Write whole-dollar amounts without ".00" ($62,812, not $62,812.00) and keep the cents when there are any ($44,696.70).

Return exactly two parts:
SUBJECT: <the subject line given in the facts, exactly>
BODY:
<the email>"""


def _context_to_prompt(ctx):
    out = []
    if ctx.get("subject"):
        out.append(f"SUBJECT to use exactly: {ctx['subject']}")
    if ctx.get("contact_first_name"):
        out.append(f"Contact first name: {ctx['contact_first_name']}")
    out.append(f"HOTEL NAME to use in the intro: {ctx.get('hotel_name')}")
    out.append(f"Legal named insured (do NOT use in the intro): {ctx['named_insured']}")
    if ctx["effective_date"]:
        out.append(f"Effective date: {ctx['effective_date']}")
    size = []
    n = ctx.get("location_count") or 0
    if n > 1:
        size.append(f"{n} locations")
    if ctx.get("total_tiv"):
        size.append(f"total insured value {ctx['total_tiv']}")
    if size:
        out.append("STATE THIS IN THE INTRO: " + ", ".join(size))

    t = ctx["totals"]
    if ctx["has_expiring"] and t["dollar_change"] and t["direction"] == "flat":
        out.append(f"HEADLINE: total premium {t['proposed']}, the same as expiring. Say the premium is unchanged.")
    elif ctx["has_expiring"] and t["dollar_change"]:
        out.append(
            f"HEADLINE: total premium {t['proposed']} versus expiring {t['expiring']}, "
            f"{'an' if t['direction'] == 'increase' else 'a'} {t['direction']} of {t['dollar_change']} ({t['pct_change']})."
        )
    elif t["proposed"]:
        out.append(f"Total proposed premium {t['proposed']}. No expiring premium on file, so do not reference any change.")
    else:
        out.append("No premium totals available. Do not state any premium figures.")

    _no_names = bool(ctx.get("carrier_names_withheld"))
    if _no_names:
        out.append("")
        out.append("CARRIER NAMES ARE WITHHELD ON THIS PROPOSAL. This overrides step 3 of the structure and the "
                   "rule to name the proposed carrier: do not name any insurance carrier anywhere in the email, "
                   "and leave the \"Proposed carriers are ...\" sentence out entirely.")
    out.append("")
    out.append("Coverages, ALREADY IN THE ORDER TO PRESENT THEM:")
    for c in ctx["coverages"]:
        bits = [f"- {c['coverage']}" if _no_names else f"- {c['coverage']}: proposed carrier {c['carrier']}"]
        if c.get("expiring_carrier"):
            same = c["expiring_carrier"].lower()[:6] in (c["carrier"] or "").lower()
            bits.append(
                f"expiring carrier {c['expiring_carrier']}"
                + (" (same carrier, renewing)" if same else " (moving carriers)")
            )
        if c["key_limit"]:
            bits.append(f"limit {c['key_limit']}")
        if c["dollar_change"]:
            bits.append(f"change {c['dollar_change']} ({c['pct_change']})")
        if c.get("deductibles"):
            bits.append("deductibles " + "; ".join(c["deductibles"]))
        out.append(", ".join(bits))

    _bullets = ctx.get("exclusion_bullets") or exclusion_bullets(ctx)
    if _bullets:
        out.append("")
        out.append("KEY EXCLUSION BULLETS (mandatory - copy each one exactly as written, one bullet each, "
                   "after the deductible bullets and before the optional coverages bullet):")
        for b in _bullets:
            out.append(f"- {b}")

    _closing = '"Supplemental applications may be needed to finalize quotes for the optional coverages."'
    alts = [c for c in ctx["optional_coverages"] if c.get("alternative_to") or c.get("excess_option_beside")]
    rec = [f"{c['coverage']} (quoted separately at {c['proposed_premium']})"
           for c in ctx["optional_coverages"] if c not in alts]
    rec += [f"{name} (not yet quoted)" for name in ctx.get("not_quoted") or []]
    if alts:
        _alt_bits = []
        for c in alts:
            if c.get("alternative_to"):
                _alt_bits.append(f"{c['coverage']} at {c['proposed_premium']}, against {c['base_premium']} for the "
                                 f"proposed {c['alternative_to']} ({c['premium_difference']})")
            else:
                _alt_bits.append(f"{c['coverage']} at {c['proposed_premium']}, an optional excess quote; the proposed "
                                 f"{c['excess_option_beside']} is {c['base_premium']}, and the facts do not say whether "
                                 f"this quote would replace it or sit above it, so follow Stefan's highlights on that "
                                 f"and otherwise call it an optional excess quote")
        out.append("")
        out.append("ALTERNATIVE QUOTES for a line that is already in the proposal, NOT included in the total premium: "
                   + "; ".join(_alt_bits)
                   + ". Give these ONE bullet after the exclusion bullets: each is available at that premium, and how "
                     "that compares with the proposed line. Say what an alternative adds or changes only where "
                     "Stefan's highlights say so, in his terms. Never call an alternative recommended."
                   + ("" if rec else f" Close that bullet with: {_closing}"))
    if rec:
        out.append("")
        out.append("RECOMMENDED OPTIONAL COVERAGES, not included in the total premium: " + ", ".join(rec)
                   + ". The email's final key-points bullet must list these as recommended but not included in the "
                     f"total premium and close with: {_closing}")

    if ctx.get("highlights"):
        out.append("")
        out.append("Highlights Stefan wants worked in (use these, they matter): " + ctx["highlights"])

    if ctx.get("signoff"):
        out.append("")
        out.append(f"Sign-off flavor to use before his name: {ctx['signoff']}")

    return _whole_dollars("\n".join(out))


# The model that writes the client email (Nov 24 2026, Stefan: "update with better model").
# OpenAI's flagship; the email is short, so the cost is a few cents a draft. The Railway variable
# EMAIL_MODEL still decides when it is set. If the chosen model errors, times out or returns
# nothing, the next one in the chain writes the email, so the feature never depends on one model.
EMAIL_MODEL_DEFAULT = "gpt-6.2-astra"
EMAIL_FALLBACK_MODELS = ("gpt-6.2-sol", "gpt-6.1-sol")


def email_models(model=None):
    """Models to try, in order, without repeats."""
    chain = [model or os.environ.get("EMAIL_MODEL") or EMAIL_MODEL_DEFAULT]
    extra = os.environ.get("EMAIL_FALLBACK_MODELS")
    for m in ([x.strip() for x in extra.split(",")] if extra else EMAIL_FALLBACK_MODELS):
        if m and m not in chain:
            chain.append(m)
    return chain


def draft_email(ctx, instruction=None, previous=None, model=None):
    """Draft (or refine) the client email. Raises on API failure."""
    from openai import OpenAI

    if not os.environ.get("OPENAI_API_KEY"):
        raise RuntimeError("OPENAI_API_KEY is not set in the environment")

    messages = [
        {"role": "system", "content": _SYSTEM_PROMPT},
        {"role": "user", "content": "Proposal facts:\n\n" + _context_to_prompt(ctx)},
    ]
    if previous:
        messages.append({"role": "assistant", "content": previous})
    if instruction:
        messages.append({
            "role": "user",
            "content": (
                "Revise the email above per this instruction. Keep every factual figure "
                "unchanged unless the instruction explicitly says otherwise. "
                "Instruction: " + instruction
            ),
        })

    def _env_num(name, default):
        try:
            return float(os.environ.get(name) or default)
        except ValueError:
            return float(default)

    # A reasoning model spends part of this allowance thinking before it writes, so the old 2,000
    # could leave nothing for the email itself.
    max_tokens = int(_env_num("EMAIL_MAX_TOKENS", 8000))
    client = OpenAI(timeout=_env_num("EMAIL_TIMEOUT_SECONDS", 150), max_retries=1)
    effort = (os.environ.get("EMAIL_REASONING_EFFORT") or "").strip()
    text, used, tried, last_err = "", "", [], None
    for _model in email_models(model):
        kwargs = {"model": _model, "messages": messages, "max_completion_tokens": max_tokens}
        if effort:
            kwargs["reasoning_effort"] = effort
        try:
            resp = client.chat.completions.create(**kwargs)
            text = (resp.choices[0].message.content or "").strip()
        except Exception as e:  # unknown model, timeout, rate limit: the next model writes it
            last_err = e
            tried.append(_model)
            logger.warning(f"Client email: {_model} failed ({type(e).__name__}: {str(e)[:200]})")
            continue
        if text:
            used = _model
            break
        last_err = RuntimeError(f"{_model} returned an empty draft")
        tried.append(_model)
        logger.warning(f"Client email: {_model} returned an empty draft")
    if not text:
        raise last_err or RuntimeError("No model returned a draft")
    logger.info(f"Client email drafted with {used}" + (f" after {', '.join(tried)} failed" if tried else ""))
    result = _split_subject_body(text)
    result["model"] = used
    result["models_failed"] = tried

    # Deterministic finish (Nov 4 2026): each line's key exclusions are their own bullet, exactly
    # as built from the forms (so none can be dropped or merged - the Sep 16 2026 guarantee), the
    # subject carries the corporate name, acronyms keep their capitals.
    result["body"] = _fix_acronyms(apply_exclusion_bullets(clean_for_paste(result.get("body", "")),
                                                           ctx.get("exclusion_bullets") or exclusion_bullets(ctx)))
    if not (instruction and re.search(r"\bplease\b", instruction, re.I)):
        result["body"] = drop_please_lead(result["body"])
    if ctx.get("carrier_names_withheld"):
        result["body"] = withhold_carriers(result["body"], ctx)
    result["body"] = clean_for_paste(result["body"])        # clean text for pasting into Outlook
    if ctx.get("subject") and not (instruction and re.search(r"\bsubject\b", instruction, re.I)):
        result["subject"] = ctx["subject"]
    result["subject"] = _fix_acronyms(result.get("subject", ""))
    result["missing_exclusions"] = missing_exclusions(ctx, result.get("body", ""))
    if result["missing_exclusions"]:
        logger.warning(f"Client email: exclusions still missing after the bullets were applied: "
                       f"{result['missing_exclusions']}")
    return result


def _excl_key(topic):
    """Loose match key: first three significant words, lower-cased."""
    words = [w for w in re.sub(r"[^a-z0-9 ]", " ", topic.lower()).split() if w not in _SMALL_WORDS]
    return " ".join(words[:3])


def missing_exclusions(ctx, body):
    """Key exclusions from the facts that the drafted body does not mention."""
    b = re.sub(r"[^a-z0-9 ]", " ", (body or "").lower())
    b = " ".join(w for w in b.split() if w not in _SMALL_WORDS)
    out = []
    for c in ctx.get("coverages") or []:
        for topic in c.get("key_exclusions") or []:
            k = _excl_key(topic)
            if k and k not in b:
                out.append(f"{c['coverage']}: {topic}")
    return out


def _split_subject_body(text):
    subject, body = "", text
    if "SUBJECT:" in text:
        after = text.split("SUBJECT:", 1)[1]
        if "BODY:" in after:
            subject, body = after.split("BODY:", 1)
        else:
            parts = after.split("\n", 1)
            subject = parts[0]
            body = parts[1] if len(parts) > 1 else ""
    return {"subject": subject.strip(), "body": body.strip()}
