"""
subjectivity_rules.py - carrier-specific clean-up of binding subjectivities (Oct 28 2026).

Stefan (Oct 28 2026): on two of his programs the carrier quote prints items that are the
broker's business, not the client's. They never go into the client proposal, and the client
gets 5 days, not 30, for the umbrella paperwork.

  Umbrella / excess with PartnerRe (Alta Risk, LLC is the program manager) - always remove:
    "Alta Risk, LLC does not accept, review, reject or approve certificates of insurance. ..."
    "When applicable, completed copy of Underlying Policy(ies) including Primary, are required
     within 60 days. Failure to provide Alta with requested Underlying Policy information ..."
    "Please return a copy of this completed form to us for our files. Thank you."
    "Net Premiums are due 20 days from Effective Date of this Coverage."
    "Your office is responsible for all Surplus Lines Filings and Taxes."
    "Within 60 Days: - Complete copies of ALL Underlying Policies not placed through Alta Risk, LLC"
  and change 30 days to 5 days for:
    "Within 30 Days: - Signed and selected TRIA"
    "Within 30 Days: - Completed SLF confirmation"
    "Within 30 Days: - Acord 125 and 131 completed and signed by the insured"

  Property with Starr Surplus Lines - always remove the broker's surplus lines obligations:
    "4. Receipt of the completed and signed Surplus Lines Tax Filing Confirmation form warranting
     that the broker/agent will accept full responsibility ... within 10 days of binding ..."
    "1) The broker/agent holds the surplus lines license in the state where coverage will be
     provided to the Insured ..."
    "2) The broker/agent accepts full responsibility for compliance, including ... the filing of
     the surplus lines affidavit ... Surplus Lines Filings Confirmation form."

Stefan (Nov 24 2026): every carrier, every coverage - two lines quotes print with their
subjectivities that are not the client's binding requirements never go into Binding Subjectivities:
    "With your signature, you hereby warrant and represent that the surplus lines licensee
     indicated above is responsible for the collection and remittance of the surplus lines taxes,
     stamping fees and/or other charges in connection with the surplus lines placement of this policy."
    "Quotes are valid for 30 days." (and its rewordings: "This quote is valid for thirty (30) days ...")
  These are matched one sentence at a time, so a validity sentence tacked onto a real item drops
  and the rest of the item stays. Binding Subjectivities only: a program template's Terms &
  Conditions keep their own "Quotation is valid for 30 days" line.

Stefan (Dec 22 2026): umbrella / excess off Great Point's UmbrellaPro (StarStone) - the
Application For Insurance entry fields listed under "(Loss History - General Liability)" never print:
    "Loss Run Valuation Date (Loss History - General Liability)", "Premium (...)", "# of Claims (...)",
    "Total Paid (...)", "Total Reserved (...)"
  The loss runs line itself ("Upload Currently Valued General Liability Loss Runs ...") stays. The
  footnote of the Minimum Requirements for Underlying Limits table ("* A Self Insured (Retained
  Limit) Endorsement ...") prints under that table in the umbrella section, not here. The answers
  StarStone's application is written on are added by starstone_umbrella.py.

The rules match on key phrases, not exact text, so numbering ("4.", "1)"), checkboxes and the
model's small rewordings do not matter. They run after extraction (the review screen shows the
cleaned list) and again in the generator, so an item never prints however it got into the data
(a re-added line, an older session, a program template). Idempotent.
"""

import logging
import re

logger = logging.getLogger(__name__)

try:
    from starstone_umbrella import (is_loss_history_entry_field, is_retained_limit_footnote,
                                    is_starstone_umbrella, prints_minimum_requirements)
except Exception as _ss_err:  # the other rules still run without the StarStone module
    logger.warning(f"StarStone umbrella rules unavailable: {_ss_err}")
    is_loss_history_entry_field = is_retained_limit_footnote = lambda t: False
    is_starstone_umbrella = prints_minimum_requirements = lambda key, cov: False

_PARTNERRE_CARRIER_RE = re.compile(r"partner\s*re\b|partnerre", re.I)
_ALTA_RE = re.compile(r"\balta\s+risk\b", re.I)
_STARR_CARRIER_RE = re.compile(r"\bstarr\b", re.I)

# (name, test) pairs; a test takes the normalised lower-case text of one item.
_PARTNERRE_REMOVE = (
    ("certificates", lambda t: re.search(r"does not (?:accept,?\s*)?(?:review|approve)\b[^.]*?certificates? of insurance", t)),
    ("underlying policies within 60 days",
     lambda t: re.search(r"cop(?:y|ies) of (?:the |all )?underlying polic", t)
     and (re.search(r"\b60\b|sixty", t) or "not placed through alta" in t)),
    ("return a copy of this form", lambda t: "please return a copy of this completed form" in t),
    ("net premiums due 20 days", lambda t: re.search(r"net premiums? (?:are|is) due (?:within )?(?:20|twenty)", t)),
    ("surplus lines filings and taxes", lambda t: re.search(r"your office is responsible for (?:all )?surplus lines", t)),
)
_PARTNERRE_FIVE_DAYS = (
    ("TRIA", lambda t: re.search(r"\btria\b|terrorism", t)),
    ("SLF confirmation", lambda t: re.search(r"\bslf\b|surplus lines? filing confirmation", t)),
    ("ACORD 125 and 131", lambda t: re.search(r"acord\s*125", t)),
)
_STARR_REMOVE = (
    ("surplus lines filing confirmation",
     lambda t: re.search(r"surplus lines (?:tax )?filings? confirmation", t)
     and re.search(r"broker|agent|within 10 days|within ten", t)),
    ("broker holds the surplus lines license", lambda t: re.search(r"broker\s*/?\s*agent holds the surplus lines license", t)),
    ("broker accepts responsibility for surplus lines compliance",
     lambda t: re.search(r"broker\s*/?\s*agent accepts full responsibility", t)),
)
# Any umbrella / excess: the application's Loss History entry fields (UmbrellaPro quotes).
_UMBRELLA_APPLICATION_REMOVE = (
    ("Loss History entry field", is_loss_history_entry_field),
)
# A StarStone umbrella whose section prints the Minimum Requirements table: its footnote goes there.
_STARSTONE_TABLE_REMOVE = (
    ("retained limit footnote", is_retained_limit_footnote),
)
_THIRTY_RE = re.compile(r"\b(within\s+)30(\s+days?\b)", re.I)
_THIRTY_WORDS_RE = re.compile(r"\bthirty\s*\(30\)\s*(days?)\b", re.I)

# Every carrier, every coverage (Stefan, Nov 24 2026). Each test takes one normalised sentence.
_THIRTY_DAYS = r"\b(?:30|thirty)\b(?:\s*\(30\))?[\s-]*(?:calendar\s+)?days?\b"
_GENERAL_REMOVE = (
    ("surplus lines licensee warranty",
     lambda t: re.search(r"surplus[\s-]+lines?[\s-]+licensee", t)
     and re.search(r"warrant|represent|indicated above|collection|remit", t)),
    # a TRIA / terrorism offer's 30 days is a real deadline, never the quote's validity
    ("quotes valid for 30 days",
     lambda t: not re.search(r"\btria\b|terroris", t)
     and (re.search(r"\b(?:quotes?|quotations?|quoted|indications?|proposals?|offers?|terms|pricing)\b"
                    r".{0,80}?\b(?:valid|good|open|expire[sd]?)\b.{0,40}?" + _THIRTY_DAYS, t)
          or re.match(r"valid (?:for )?(?:a period of )?" + _THIRTY_DAYS, t))),
    # The wholesaler's own condition on the retail broker, and it names the wholesaler
    # ("The attached quotation may not be bound without a fully executed CRC brokerage
    # agreement."). Never client-facing (Nov 30 2026, RR Bensalem).
    ("wholesaler brokerage agreement",
     lambda t: re.search(r"\bbrokerage agreement\b", t)
     and re.search(r"fully executed|may not be bound|cannot be bound|prior to bind|before bind|required to bind", t)),
    # The wholesaler's licensing note to the retail broker ("If insured is located outside your
    # resident state, you must hold appropriate non-resident license prior to binding.").
    ("broker non-resident license",
     lambda t: re.search(r"\bnon[\s-]?resident licen[sc]e", t) and re.search(r"\byou(?:r)?\b|broker|agent|produc", t)),
)
_SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?;])\s+")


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


def _is_umbrella_key(key):
    k = str(key or "").lower()
    return k.startswith("umbrella") or k.startswith("excess_liability") or k in ("excess", "excess_layer_2",
                                                                               "excess_layer_3")


def _is_property_key(key):
    k = str(key or "").lower()
    return k.startswith("property") or k.startswith("excess_property")


def is_partnerre(key, cov):
    if not isinstance(cov, dict):
        return False
    if cov.get("program_template") == "partnerre_umbrella":
        return True
    if not (_is_umbrella_key(key) or _PARTNERRE_CARRIER_RE.search(str(cov.get("carrier") or ""))):
        return False
    if _PARTNERRE_CARRIER_RE.search(str(cov.get("carrier") or "")):
        return True
    blob = " ".join(_text(x) for x in (cov.get("subjectivities") or []) + (cov.get("terms_conditions") or [])
                    if x is not None)
    return bool(_ALTA_RE.search(blob))


def is_starr_property(key, cov):
    if not isinstance(cov, dict):
        return False
    if cov.get("program_template") == "starr_property":
        return True
    return _is_property_key(key) and bool(_STARR_CARRIER_RE.search(str(cov.get("carrier") or "")))


def _set_text(item, new):
    if isinstance(item, dict):
        out = dict(item)
        for k in ("description", "text", "subjectivity", "condition", "item", "name"):
            if isinstance(out.get(k), str) and out[k].strip():
                out[k] = new
                return out
        out["description"] = new
        return out
    return new


def general_rule(text):
    """Name of the every-carrier rule one sentence matches ("" when none)."""
    t = _norm(text)
    if t:
        for name, test in _GENERAL_REMOVE:
            if test(t):
                return name
    return ""


def _strip_general(raw):
    """Drop the sentences of one item that an every-carrier rule matches.
    Returns (new_text, removed_sentences); new_text is None when nothing of the item is left."""
    pieces = _SENTENCE_SPLIT_RE.split(str(raw or "").strip())
    kept, gone = [], []
    for p in pieces:
        (gone if general_rule(p) else kept).append(p.strip())
    if not gone:
        return raw, []
    rest = " ".join(p for p in kept if p).strip().rstrip(";,:-– ").strip()
    left = _norm(rest)
    if not re.search(r"[a-z]{2}", left) or re.fullmatch(r"(?:please )?note:?", left):
        return None, gone
    return rest, gone


def clean_items(key, cov, items, rewrite=True, general=True):
    """Return (kept_items, removed_texts, changed_pairs) for one list on one coverage.
    `general` applies the every-carrier rules (Binding Subjectivities, not Terms & Conditions)."""
    if not isinstance(items, list):
        return items, [], []
    partnerre = is_partnerre(key, cov)
    starr = is_starr_property(key, cov)
    umbrella = _is_umbrella_key(key)
    if not (partnerre or starr or umbrella or general):
        return items, [], []
    removes = ((_PARTNERRE_REMOVE if partnerre else ()) + (_STARR_REMOVE if starr else ())
               + (_UMBRELLA_APPLICATION_REMOVE if umbrella else ())
               + (_STARSTONE_TABLE_REMOVE if prints_minimum_requirements(key, cov) else ()))
    kept, removed, changed = [], [], []
    for it in items:
        raw = _text(it)
        t = _norm(raw)
        if t and any(test(t) for _n, test in removes):
            removed.append(raw.strip())
            continue
        if general and t:
            new, gone = _strip_general(raw)
            if gone:
                removed.extend(gone)
                if new is None:
                    continue
                it = _set_text(it, new)
                raw, t = new, _norm(new)
        if rewrite and partnerre and t and any(test(t) for _n, test in _PARTNERRE_FIVE_DAYS):
            new = _THIRTY_RE.sub(lambda m: m.group(1) + "5" + m.group(2), raw)
            new = _THIRTY_WORDS_RE.sub(lambda m: "five (5) " + m.group(1), new)
            if new != raw:
                changed.append((raw.strip(), new.strip()))
                it = _set_text(it, new)
        kept.append(it)
    return kept, removed, changed


def clean_coverage(key, cov):
    """Clean one coverage in place: subjectivities (remove + 5-day rewrite) and, for the program
    templates' wording, terms_conditions (remove only). Returns (removed, changed)."""
    removed, changed = [], []
    if not isinstance(cov, dict):
        return removed, changed
    subs, r1, c1 = clean_items(key, cov, cov.get("subjectivities"))
    if r1 or c1:
        cov["subjectivities"] = subs
    terms, r2, _c2 = clean_items(key, cov, cov.get("terms_conditions"), rewrite=False, general=False)
    if r2:
        cov["terms_conditions"] = terms
    return r1 + r2, c1


def run_subjectivity_rules(data, items=None):
    """Extraction pass: apply the rules to every coverage and note what changed for the review
    screen. `items` is unused (same signature as the other quote detail passes)."""
    notes = []
    covs = data.get("coverages") if isinstance(data, dict) else None
    if not isinstance(covs, dict):
        return notes
    general = {}
    for key, cov in covs.items():
        partnerre, starr = is_partnerre(key, cov), is_starr_property(key, cov)
        removed, changed = clean_coverage(key, cov)
        if not (removed or changed):
            continue
        logger.info(f"Subjectivity rules [{key}]: removed {removed}; changed {changed}")
        own, fields, footnote = [], 0, 0
        for r in removed:
            name = general_rule(r)
            if name:
                general[name] = general.get(name, 0) + 1
            elif is_loss_history_entry_field(_norm(r)):
                fields += 1
            elif is_retained_limit_footnote(_norm(r)):
                footnote += 1
            else:
                own.append(r)
        if not (own or changed or fields or footnote):
            continue
        who = ("PartnerRe umbrella" if partnerre else "Starr property" if starr
               else "StarStone umbrella" if is_starstone_umbrella(key, cov) else key)
        parts = []
        if fields:
            parts.append(f"left off {fields} Loss History entry line{'s' if fields != 1 else ''} "
                         f"(application fields, not requirements)")
        if footnote:
            parts.append("moved the retained limit footnote under the Minimum Requirements table")
        if own:
            parts.append(f"left off {len(own)} broker item{'s' if len(own) != 1 else ''}")
        if changed:
            parts.append(f"changed {len(changed)} deadline{'s' if len(changed) != 1 else ''} from 30 to 5 days")
        notes.append(f"Subjectivities ({who}): " + " and ".join(parts) + " per the standing rule.")
    if general:
        n = sum(general.values())
        notes.append(f"Subjectivities: left off {n} item{'s' if n != 1 else ''} ({', '.join(general)}) "
                     f"per the standing rule.")
    if notes:
        ws = data.get("warnings")
        if not isinstance(ws, list):
            ws = [ws] if isinstance(ws, str) and ws.strip() else []
        data["warnings"] = ws + notes
    return notes
