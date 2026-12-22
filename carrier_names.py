# -*- coding: utf-8 -*-
"""Carrier names off the proposal (Stefan, Dec 22 2026: "add option to remove carrier names
including names mentioned in the forms lists").

The option is a tick on the review screen, saved with the proposal data as
proposal_options.hide_carrier_names. It is off unless ticked. When it is on:

  * proposal_generator leaves out the Carrier rows and columns (Premium Summary, Recommended
    Optional Coverages, Coverage Summary, Underlying Insurance, Tower, Carrier Ratings), heads
    the payment terms and the subjectivities by line of coverage, and calls a second quote of a
    line "Option N" instead of naming it by its carrier;
  * scrub_document() then takes the names out of the text that is left: forms lists,
    subjectivities, terms, warrants, payment terms, policy form rows, notes.

Which names:

  * every carrier named on the quotes (each coverage's carrier, the underlying and tower
    carriers of an umbrella, the payment terms, the HotelBound insurers), in two forms:
      - the company name ("Scottsdale Insurance Company", "StarStone Spec Ins Co", and a sister
        company such as "StarStone National Insurance Company"): removed everywhere;
      - the short name standing alone ("StarStone Cover Page", "Signed Vantage application"):
        removed from quote text only, never from a location, a named insured or HUB's own
        pages, and never when the same word is part of a location or insured name on this
        account (Lexington Insurance Company with a hotel in Lexington, SC) or is an ordinary
        word (Summit, Liberty). Those are reported back instead of guessed at;
  * any other name typed next to the option (a program or parent company name): removed from
    quote text, like a short name, in any letter case.

What goes in its place: in a title (a forms list row, a policy form) the name is dropped
("StarStone Cover Page" -> "Cover Page"); in a sentence it becomes "the carrier" or "carrier"
("Signed Vantage application" -> "Signed carrier application"). Form numbers are not names and
are left as printed.

The data is never changed: the rules that read carrier names (subjectivity rules, forms audit,
location ticks, premium checks) run exactly as they do with the option off.
"""
import contextlib
import logging
import re
import threading

logger = logging.getLogger(__name__)

OPTIONS_KEY = "proposal_options"
HIDE_KEY = "hide_carrier_names"
EXTRA_KEY = "also_remove"

_ctx = threading.local()


# ── the option ───────────────────────────────────────────────────────────────────────────────

def options(data):
    opts = data.get(OPTIONS_KEY) if isinstance(data, dict) else None
    return opts if isinstance(opts, dict) else {}


def is_on(data):
    v = options(data).get(HIDE_KEY)
    if isinstance(v, str):
        return v.strip().lower() in ("1", "true", "yes", "on")
    return bool(v)


def extra_names(data):
    """Other names typed on the review screen, as a list. Commas, semicolons or new lines
    separate them; anything shorter than three characters is ignored."""
    raw = options(data).get(EXTRA_KEY)
    if isinstance(raw, (list, tuple)):
        parts = [str(x or "") for x in raw]
    else:
        parts = re.split(r"[,;\n]+", str(raw or ""))
    out, seen = [], set()
    for p in parts:
        p = " ".join(p.split()).strip(" .\"'")
        if len(p) >= 3 and re.search(r"[A-Za-z]", p) and p.lower() not in seen:
            seen.add(p.lower())
            out.append(p)
    return out


def active():
    """True while a proposal (or its client email) is being built with the option on."""
    return bool(getattr(_ctx, "on", False))


@contextlib.contextmanager
def withheld(data):
    """Everything built inside this block leaves carrier names out when the option is on."""
    prev = getattr(_ctx, "on", False)
    _ctx.on = is_on(data)
    try:
        yield _ctx.on
    finally:
        _ctx.on = prev


# ── which names ──────────────────────────────────────────────────────────────────────────────

_NOT_A_NAME = {
    "", "n/a", "na", "none", "tbd", "tba", "various", "unknown", "to be determined", "see schedule",
    "per schedule", "same", "self-insured", "self insured", "not applicable", "primary", "expiring",
    "commission", "broker fee", "broker", "carrier", "insurer", "the carrier", "see quote", "multiple",
}
# Words that make a company name an insurer's name.
_INS = {"insurance", "ins", "assurance", "indemnity", "reinsurance", "underwriters", "underwriter",
        "mutual", "casualty", "surety", "syndicate", "syndicates"}
# Words that sit between the short name and the insurer word ("Starr Surplus Lines Insurance").
_CONNECT = {"specialty", "speciality", "surplus", "lines", "excess", "and", "&", "e&s", "national",
            "property", "fire", "marine", "risk", "general", "american", "america", "us", "usa",
            "global", "international", "commercial", "standard", "re", "reciprocal", "premier",
            "select", "preferred", "prime", "home", "auto", "life"}
# Words that follow the insurer word.
_AFTER = {"company", "co", "corporation", "corp", "group", "inc", "incorporated", "ltd", "limited",
          "llc", "plc", "solutions", "services", "exchange", "association", "fund", "holdings",
          "se", "sa", "ag", "nv"}
# A short name that is only place or direction words is not taken out when it stands alone.
_PLACE = {
    "united", "states", "state", "new", "old", "north", "south", "east", "west", "northern",
    "southern", "eastern", "western", "central", "great", "lakes", "american", "america",
    "national", "republic", "world", "farm", "first", "international", "york", "hampshire",
    "jersey", "mexico", "carolina", "dakota", "virginia", "rhode", "island", "midwest",
    "alabama", "alaska", "arizona", "arkansas", "california", "colorado", "connecticut",
    "delaware", "florida", "georgia", "hawaii", "idaho", "illinois", "indiana", "iowa", "kansas",
    "kentucky", "louisiana", "maine", "maryland", "massachusetts", "michigan", "minnesota",
    "mississippi", "missouri", "montana", "nebraska", "nevada", "ohio", "oklahoma", "oregon",
    "pennsylvania", "tennessee", "texas", "utah", "vermont", "washington", "wisconsin", "wyoming",
}
# A one-word short name that is an ordinary word is not taken out when it stands alone.
_ORDINARY = _PLACE | {
    "general", "star", "guard", "summit", "century", "security", "safety", "liberty", "colony",
    "federal", "home", "auto", "hotel", "hospitality", "commercial", "professional", "sun", "blue",
    "red", "golden", "gold", "silver", "premier", "prime", "select", "preferred", "certain",
    "members", "marine", "life", "health", "trust", "public", "service", "global", "universal",
    "standard", "capitol", "capital", "allied", "alliance", "associated", "accident", "fidelity",
    "guarantee", "guaranty", "title", "technology", "owners", "employers", "workers", "property",
    "casualty", "liability", "umbrella", "excess", "primary", "tower", "mount", "atlantic",
    "pacific", "continental", "hub", "the", "citizens", "peoples", "family", "union", "unity",
    "pioneer", "frontier", "heritage", "legacy", "patriot", "eagle", "falcon", "beacon", "harbor",
    "anchor", "bridge", "crown", "diamond", "sterling", "pinnacle", "apex", "peak", "vista",
    "horizon", "landmark", "monument", "majestic", "royal", "imperial", "empire", "elite",
    "classic", "modern", "direct", "express", "access", "advantage", "benchmark", "guide",
    "shield", "armor", "sentinel", "sentry", "guardian", "protective", "protection", "secure",
    "merchants", "farmers", "builders", "motorists", "progressive", "safeco", "integrity",
    "independent", "mutual", "specialty", "surplus", "lines", "risk", "company", "insurance",
}
_ORDINARY |= _INS | _CONNECT | _AFTER
# A "carrier" field that holds one of these and no insurer word is not a company name
# ("General Liability", "Package", "See schedule").
_COVERAGE_TERMS = {
    "liability", "umbrella", "coverage", "coverages", "policy", "policies", "auto", "automobile",
    "workers", "comp", "liquor", "crime", "cyber", "flood", "terrorism", "package", "quote",
    "option", "layer", "primary", "employment", "practices", "epli", "gl", "wc", "bop",
    "deductible", "premium", "limit", "limits", "schedule", "underlying", "various", "multiple",
    "per", "see", "attached", "hotel", "motel", "expiring", "current", "incumbent", "tbd",
}
# A carrier's own words that are also coverage words: never swallowed after a bare short name
# ("Beazley Excess Liability Form" keeps "Excess").
_COVERAGE_WORDS = {"excess", "property", "casualty", "fire", "marine", "general", "liability",
                   "auto", "umbrella", "and", "&", "of", "the", "commercial", "life", "home"}

_ABBR = {
    "insurance": r"ins(?:urance)?", "ins": r"ins(?:urance)?",
    "company": r"co(?:mpany)?", "co": r"co(?:mpany)?",
    "corporation": r"corp(?:oration)?", "corp": r"corp(?:oration)?",
    "incorporated": r"inc(?:orporated)?", "inc": r"inc(?:orporated)?",
    "limited": r"(?:ltd|limited)", "ltd": r"(?:ltd|limited)",
    "and": r"(?:and|&)", "&": r"(?:and|&)",
    "specialty": r"spec(?:ialty|iality)?", "speciality": r"spec(?:ialty|iality)?",
}
_SEP = r"\.?,?\s+"                       # between two words of a name
_L = r"(?<![\w&'’\-])"                   # a name starts on a word boundary
_R = r"(?![\w&])"                        # and ends on one
# the full stop of a closing abbreviation belongs to the name: "Insurance Co.", "Insurance, Inc."
_DOT = r"(?:(?<=\bco)\.|(?<=\b(?:inc|ltd|ins))\.|(?<=\b(?:corp|spec))\.)?"


def _alt(words):
    return "|".join(sorted({_ABBR.get(w, re.escape(w)) for w in words}, key=len, reverse=True))


_INS_ALT = r"syndicates?\s+\d{3,4}|" + _alt(_INS)
_CONNECT_ALT = _alt(_CONNECT)
_AFTER_ALT = _alt(_AFTER)


def _clean(name):
    name = " ".join(str(name or "").split())
    name = re.sub(r"\s*\([^)]*\)", "", name)          # (Non-Admitted), (HotelBound), (GL)
    return name.strip(" ,;:-")


def _tokens(name):
    name = re.sub(r"^\s*the\s+", "", name, flags=re.I)
    return re.findall(r"[A-Za-z0-9&][A-Za-z0-9&'’\-]*", name)


def _tok_rx(tok):
    """One word of a name, tolerant of the usual abbreviations and of a CamelCase name written
    as two words (StarStone / Star Stone, PartnerRe / Partner Re)."""
    t = tok.lower()
    if t in _ABBR:
        return _ABBR[t]
    pieces = [p for p in re.split(r"(?<=[a-z])(?=[A-Z])", tok) if p]
    rx = r"\s?".join(re.escape(p) for p in pieces)
    return re.sub(r"\\?['’]", "['’]?", rx)


def _nested(tokens):
    """Each further word of the name is optional, in order: (?: Surplus(?: Lines(?: Insurance)?)?)?"""
    rx = ""
    for tok in reversed(tokens):
        rx = f"(?:{_SEP}{_tok_rx(tok)}{rx})?"
    return rx


def _add_name(out, seen, value):
    if isinstance(value, (list, tuple)):
        for v in value:
            _add_name(out, seen, v)
        return
    if not isinstance(value, str):
        return
    for part in re.split(r"\s*(?:/|;|\n)\s*", value):
        name = _clean(part)
        if name.lower() in _NOT_A_NAME or not re.search(r"[A-Za-z]{3}", name):
            continue
        words = [t.lower() for t in _tokens(name)]
        if len(words) > 9 or (not any(w in _INS for w in words) and any(w in _COVERAGE_TERMS for w in words)):
            continue                                 # a line of coverage or a sentence, not a company
        if name.lower() not in seen:
            seen.add(name.lower())
            out.append(name)


def carriers_named(data):
    """Every carrier the proposal data names, as written, in the order met."""
    out, seen = [], set()
    data = data if isinstance(data, dict) else {}
    covs = data.get("coverages")
    for cov in (covs.values() if isinstance(covs, dict) else []):
        if not isinstance(cov, dict):
            continue
        _add_name(out, seen, cov.get("carrier"))
        for field in ("underlying_insurance", "tower_structure"):
            rows = cov.get(field)
            for row in (rows if isinstance(rows, list) else []):
                if isinstance(row, dict):
                    _add_name(out, seen, row.get("carrier"))
        hb = cov.get("hotelbound")
        if isinstance(hb, dict) and hb.get("detected"):
            _add_name(out, seen, hb.get("lead_insurer"))
            sl = hb.get("shared_limits") if isinstance(hb.get("shared_limits"), dict) else {}
            _add_name(out, seen, sl.get("aggregate_layer_insurer") or "Navigators Specialty Insurance Company")
            _add_name(out, seen, sl.get("eb_carrier"))
    pos = data.get("payment_options")
    for po in (pos if isinstance(pos, list) else [pos]):
        if isinstance(po, dict):
            _add_name(out, seen, po.get("carrier"))
    ed = data.get("expiring_details")
    for row in (ed.values() if isinstance(ed, dict) else []):
        if isinstance(row, dict):
            _add_name(out, seen, row.get("carrier"))
    return out


_ACCOUNT_FIELDS = ("address", "mailing_address", "city", "name", "named_insured", "dba", "brand_dba",
                   "corporate_entity", "corporate_name", "entity", "location", "premises",
                   "property_name", "hotel_name", "brand", "contact_name", "quote_named_insured")
_ACCOUNT_LISTS = ("named_insureds", "additional_named_insureds", "additional_insureds", "locations",
                  "designated_premises", "schedule_of_values", "schedule_of_classes",
                  "covered_locations", "additional_interests")


def _account_text(data):
    """The account's own names and addresses, lower-cased: client, insureds, hotels, locations."""
    bits = []

    def take(v, depth=0):
        if isinstance(v, str):
            bits.append(v)
        elif isinstance(v, dict) and depth < 4:
            for k, x in v.items():
                if k in _ACCOUNT_FIELDS or k in _ACCOUNT_LISTS or isinstance(x, (dict, list)):
                    take(x, depth + 1)
        elif isinstance(v, list) and depth < 4:
            for x in v:
                take(x, depth + 1)

    data = data if isinstance(data, dict) else {}
    bits.append(str(data.get("client_name") or ""))
    ci = data.get("client_info")
    if isinstance(ci, dict):
        bits.extend(str(x) for x in ci.values() if isinstance(x, str))
    for k in _ACCOUNT_LISTS:
        take(data.get(k))
    sov = data.get("sov_data")
    if isinstance(sov, dict):
        for loc in (sov.get("locations") if isinstance(sov.get("locations"), list) else []):
            if isinstance(loc, dict):
                bits.extend(str(x) for x in loc.values() if isinstance(x, str))
    covs = data.get("coverages")
    for cov in (covs.values() if isinstance(covs, dict) else []):
        if not isinstance(cov, dict):
            continue
        for k in _ACCOUNT_FIELDS:
            if isinstance(cov.get(k), str):
                bits.append(cov[k])
        for k in _ACCOUNT_LISTS:
            take(cov.get(k))
    return " \n ".join(bits).lower()


_LLOYDS_FULL = (r"(?i:(?:certain\s+)?underwriters\s+at\s+lloyd['’]?s(?:,?\s*(?:of\s+)?london)?"
                r"|lloyd['’]?s(?:\s+of\s+london|,\s*london|\s+syndicates?(?:\s+\d{3,4})?|\s+underwriters)?)")
_LLOYDS_WORDS = re.compile(r"(?:certain\s+)?underwriters\s+at\s+lloyd['’]?s|lloyd['’]?s(?:\s+of\s+london)?"
                           r"|,?\s*london\b|\bat\s*$", re.I)


class Names:
    """The compiled name patterns for one proposal.

    full_rx   company names: taken out everywhere, any letter case
    cased_rx  company names that begin with an ordinary word ("National Casualty Company",
              "Federal Insurance Company"): everywhere, but only as written with a capital
    brand_rx  short names standing alone: quote text only, only with a capital
    extra_rx  the names typed on the review screen: quote text only, any letter case
    """

    def __init__(self, data=None, carriers=None, extras=None, account=None):
        """From the proposal data, or from explicit lists (the client email passes the names and
        the account's own names it was built with)."""
        self.carriers = list(carriers) if carriers is not None else carriers_named(data)
        self.extras = list(extras) if extras is not None else extra_names(data)
        self.kept = []            # short names left alone, with the reason
        self.short = []           # short names taken out where they stand alone
        full, cased, brand = [], [], []
        account = str(account).lower() if account is not None else _account_text(data)
        seen_brand = set()
        tail = rf"(?:{_SEP}(?:{_INS_ALT}|{_AFTER_ALT}|lines))*"
        for raw in self.carriers:
            name = raw
            if "lloyd" in name.lower():
                full.append(_LLOYDS_FULL)
                name = _clean(_LLOYDS_WORDS.sub(" ", name))
                if not re.search(r"[A-Za-z]{3}", name):
                    continue
            toks = _tokens(name)
            if not toks:
                continue
            low = [t.lower() for t in toks]
            n_brand = 1
            while n_brand < len(toks) and low[n_brand] not in (_INS | _CONNECT | _AFTER):
                n_brand += 1
            b_toks, rest = toks[:n_brand], toks[n_brand:]
            b_rx = _SEP.join(_tok_rx(t) for t in b_toks)
            ordinary = self._ordinary(b_toks)
            ins_at = next((i for i, t in enumerate(rest) if t.lower() in _INS), None)

            def chain(tokens):
                return "".join(_SEP + _tok_rx(t) for t in tokens)

            if ordinary:
                # "National Casualty Company", "Great American Insurance Group": the name through
                # its insurer word and a company word. Nothing shorter, or "property and casualty"
                # would go from HUB's own pages.
                alts = []
                if ins_at is not None:
                    after_at = next((i for i, t in enumerate(rest) if i > ins_at and t.lower() in _AFTER), None)
                    more = rest[after_at + 1:] if after_at is not None else []
                    alts.append(b_rx + chain(rest[:ins_at + 1])
                                + rf"(?:{_SEP}(?:{_INS_ALT}|{_CONNECT_ALT}))*{_SEP}(?:{_AFTER_ALT})" + _nested(more))
                    if after_at is None:
                        alts.append(b_rx + chain(rest))          # "Liberty Mutual", as written
                elif rest:
                    alts.append(b_rx + chain(rest))
                if alts:
                    cased.append(rf"{_L}(?i:(?:{'|'.join(alts)}){tail}{_DOT}){_R}")
            else:
                # a sister company: the short name, connecting words, then an insurer word
                generic = rf"{b_rx}(?:{_SEP}(?:{_CONNECT_ALT}))*?{_SEP}(?:{_INS_ALT})"
                if ins_at is not None:
                    own = b_rx + chain(rest[:ins_at + 1]) + _nested(rest[ins_at + 1:])
                    full.append(rf"{_L}(?i:(?:{own}|{generic}){tail}{_DOT}){_R}")
                elif rest:
                    full.append(rf"{_L}(?i:(?:{b_rx}{chain(rest)}|{generic}){tail}{_DOT}){_R}")
                else:
                    full.append(rf"{_L}(?i:{generic}{tail}{_DOT}){_R}")
            # the short name standing alone
            b_text = " ".join(b_toks)
            if b_text.lower() in seen_brand:
                continue
            seen_brand.add(b_text.lower())
            why = ordinary
            if not why and any(t.lower() in _COVERAGE_TERMS for t in b_toks):
                why = "an ordinary word"
            if not why and re.search(rf"{_L}(?:{b_rx}){_R}", account, re.I):
                why = "also part of a location or insured name on this account"
            if why:
                self.kept.append({"name": b_text, "why": why,
                                  "rx": re.compile(rf"{_L}(?i:{b_rx}){_R}")})
                continue
            swallow = []
            for t in rest:
                if t.lower() in _COVERAGE_WORDS:
                    break
                swallow.append(t)
            sister = r"(?:\s+(?:Specialty|National|E&S|Indemnity|Surplus\s+Lines|Group)\b)?"
            brand.append(rf"{_L}(?i:{b_rx}{_nested(swallow)}{sister}){_R}")
            self.short.append(b_text)
        extra = [rf"{_L}(?i:" + r"\s+".join(_tok_rx(t) for t in raw.split()) + rf"){_R}" for raw in self.extras]

        def one(patterns):
            # longest first, so a whole name goes in one piece
            patterns = sorted(set(patterns), key=len, reverse=True)
            return re.compile("|".join(patterns)) if patterns else None

        self.full_rx, self.cased_rx, self.brand_rx, self.extra_rx = one(full), one(cased), one(brand), one(extra)

    @staticmethod
    def _ordinary(b_toks):
        words = [t.lower() for t in b_toks]
        if len(words) == 1:
            w = words[0]
            if w in _ORDINARY:
                return "an ordinary word"
            if len(w) < 4 and not (b_toks[0].isupper() and len(w) >= 3):
                return "too short to tell apart"
        elif all(w in _PLACE for w in words):
            return "an ordinary phrase"
        return None

    def __bool__(self):
        return bool(self.full_rx or self.cased_rx or self.brand_rx or self.extra_rx)


# ── taking a name out of a piece of text ─────────────────────────────────────────────────────

_M = "\uE000"                             # where a name was dropped
_SEPS = "-–—:|/,"
_LEAD = re.compile(r"^\s*(?:[☐☑•▪◦*\-–]|\d{1,3}[.)])?\s*")
# What follows a name used as a noun ("required by Kinsale prior to binding").
_NOUN_FOLLOW = {
    "is", "are", "was", "were", "will", "would", "may", "might", "must", "shall", "should", "can",
    "could", "has", "have", "had", "does", "do", "did", "requires", "require", "required", "reserves",
    "reserve", "needs", "need", "agrees", "agree", "accepts", "accept", "reviews", "review",
    "retains", "retain", "offers", "offer", "provides", "provide", "uses", "use", "to", "by", "for",
    "in", "on", "at", "of", "from", "with", "and", "or", "if", "when", "that", "which", "who",
    "prior", "before", "after", "within", "no", "not", "as", "until", "unless", "upon", "directly",
    "also", "only", "then", "cannot", "won't", "kept", "held", "came", "wrote", "writes", "wants",
    "remains", "stays", "continues", "insures", "pays", "paid", "gave", "gives", "took", "takes",
}
_PREPS = {"by", "with", "from", "to", "of", "at", "per", "through", "via", "for", "in", "on", "into",
          "upon", "against", "between"}


def _decide(m, title):
    s = m.string
    a, b = m.span()
    before, after = s[:a], s[b:]
    at_start = before.strip() == ""
    at_end = after.strip(" \t.;,") == ""
    prev_ch = before.rstrip()[-1:]
    next_ch = after.lstrip()[:1]
    nxt = re.match(r"\s*([A-Za-z][\w'’\-]*)", after)
    next_word = nxt.group(1) if nxt else ""
    prv = re.search(r"([A-Za-z][\w'’\-]*)\s*$", before)
    prev_word = prv.group(1).lower() if prv else ""
    if prev_ch and next_ch and prev_ch in "([" and next_ch in ")]":
        return _M
    possessive = bool(re.match(r"['’]s\b", after))
    if title:
        if at_end and not at_start and prev_word in _PREPS:
            return "the carrier"
        if at_end and prev_word == "the" and re.search(r"\b(?:%s)\s+the\s*$" % "|".join(sorted(_PREPS)), before, re.I):
            return "carrier"
        return _M
    sentence_start = at_start or (prev_ch != "" and prev_ch in ".!?")

    # "... Insurance, Inc. Coverage applies": the abbreviation's full stop also ended the sentence
    stop = "." if (m.group(0).endswith(".") and re.match(r"\s+[A-Z(☐]|\s*$", after)) else ""

    def cap(text):
        return (text[:1].upper() + text[1:] if sentence_start else text) + stop

    if possessive:
        return "The carrier" if sentence_start else "the carrier"
    if at_start and at_end:
        return _M
    if at_end and prev_ch and prev_ch in _SEPS:
        return _M
    if at_start and next_ch and next_ch in _SEPS:
        return _M
    if at_start and next_word[:1].isupper() and next_word.lower() not in _NOUN_FOLLOW:
        return _M                                   # reads as a title: "StarStone Cover Page"
    verb_next = next_word.lower() in _NOUN_FOLLOW or (next_word.islower() and next_word.endswith("ed"))
    if stop or not next_word or verb_next or (next_ch != "" and next_ch in ".,;:)"):
        return cap("the carrier")                   # the name was a noun: "required by Kinsale prior to ..."
    return cap("carrier")


def _finish(body):
    t = body
    t = re.sub(rf"[(\[]\s*{_M}\s*[)\]]", "", t)
    t = re.sub(rf"{_M}['’]s\b", _M, t)
    t = re.sub(rf"(?:{_M}\s*)+", _M, t)
    t = re.sub(rf"\b[Tt][Hh][Ee]\s+{_M}", _M, t)                       # "The <name> Privacy Notice"
    t = re.sub(rf"^\s*{_M}\s*[{re.escape(_SEPS)};]*\s*", "", t)
    t = re.sub(rf"\s*[{re.escape(_SEPS)};]*\s*{_M}\s*$", "", t)
    t = re.sub(rf"\s*[{re.escape(_SEPS)}]\s*{_M}\s*(?=[{re.escape(_SEPS)};.)])", "", t)
    t = re.sub(rf"\s*{_M}\s*", " ", t)
    # one mention where two names stood side by side ("Beazley Syndicate 2623 at Lloyd's")
    t = re.sub(r"\b((?:the\s+)?carrier)(?:\s*(?:,|/|&|\band\b|\bat\b|\bof\b)\s*(?:the\s+)?carrier\b)+", r"\1", t, flags=re.I)
    t = re.sub(r"\b(the)\s+the\s+carrier\b", r"\1 carrier", t, flags=re.I)
    t = re.sub(r"\b(a|an)\s+the\s+carrier\b", r"the carrier", t, flags=re.I)
    t = re.sub(r"\b(carrier)\.\s+(?=[a-z])", r"\1 ", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    t = re.sub(r"[ \t]+([,.;:)])", r"\1", t)
    t = re.sub(r"\(\s+", "(", t)
    return t.strip(" \t")


def scrub(text, names, title=False, short=True):
    """`text` without the carrier names. title=True drops a name ("StarStone Cover Page" ->
    "Cover Page"); otherwise a name inside a sentence becomes "the carrier" / "carrier".
    short=False leaves a short name standing alone untouched (locations, insureds)."""
    if not isinstance(text, str) or not text or not names:
        return text
    lead = _LEAD.match(text).group(0)
    body = text[len(lead):]
    hits = 0

    def _sub(rx, check_case):
        nonlocal body, hits
        if rx is None:
            return

        def repl(m):
            nonlocal hits
            if check_case and not m.group(0)[:1].isupper():
                return m.group(0)                  # "accredited" the word, not the company
            if check_case and re.match(r"\s+(?:checks?|cheques?)\b", m.string[m.end():], re.I):
                return m.group(0)                  # "Travelers Checks" is a coverage
            hits += 1
            return _decide(m, title)

        body = rx.sub(repl, body)

    _sub(names.full_rx, False)
    _sub(names.cased_rx, True)
    if short:
        _sub(names.extra_rx, False)
        _sub(names.brand_rx, True)
    if not hits:
        return text
    return lead + _finish(body)


def found(text, names, short=True):
    """The names still standing in `text` (used to check the finished document)."""
    out = []
    if not isinstance(text, str) or not names:
        return out
    if names.full_rx is not None:
        out.extend(m.group(0) for m in names.full_rx.finditer(text))
    if names.cased_rx is not None:
        out.extend(m.group(0) for m in names.cased_rx.finditer(text) if m.group(0)[:1].isupper())
    if short and names.extra_rx is not None:
        out.extend(m.group(0) for m in names.extra_rx.finditer(text))
    if short and names.brand_rx is not None:
        out.extend(m.group(0) for m in names.brand_rx.finditer(text) if m.group(0)[:1].isupper())
    return out


# ── the finished document ────────────────────────────────────────────────────────────────────

# Sections that hold the account's own names or HUB's own wording: a short name standing alone
# is never touched there.
_OWN_SECTIONS = {
    "", "commercial insurance proposal", "your service team", "named insureds",
    "information summary", "schedule of locations", "confirmation to bind agreement",
    "electronic documents consent", "general statement", "property coverage definitions",
    "how we get paid", "our commitment — the hub advantage",
    "terrorism risk insurance act (tria) disclosure", "california licenses",
    "coverage recommendations",
}
_OWN_SUBSECTION = re.compile(
    r"schedule of (?:insured )?values|coverage by location|schedule of hazards|exposures|rating basis"
    r"|vehicle schedule|rated drivers|covered locations|named insured|additional insureds"
    r"|additional interests|premium development", re.I)
_OWN_HEADER_CELL = re.compile(r"address|property name|named insured|corporate name|dba|driver|\bvin\b"
                              r"|location|entity name|\brole\b", re.I)
_PROSE_HEADER_CELL = re.compile(r"condition|payment terms|warrant|consequence|confirmation|what it means", re.I)

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _heading_level(paragraph):
    """2 for a section title (22 pt bold), 1 for a subsection title (14 pt bold), else 0."""
    for run in paragraph.runs:
        if not run.text.strip():
            continue
        size = run.font.size.pt if run.font.size is not None else 0
        if run.font.bold and size >= 20:
            return 2
        if run.font.bold and 13.5 <= size < 20:
            return 1
        return 0
    return 0


def _scrub_paragraph(paragraph, names, title, short, stats):
    runs = paragraph.runs
    if not runs:
        return
    whole = "".join(r.text for r in runs)
    if not whole.strip() or not found(whole, names, short):
        return
    if len(runs) == 1:
        new = scrub(whole, names, title=title, short=short)
        if new != whole:
            runs[0].text = new
            stats["changed"] += 1
        return
    for r in runs:
        new = scrub(r.text, names, title=title, short=short)
        if new != r.text:
            # keep the space between two runs when a name at the edge of one was dropped
            if r.text[:1].isspace() and not new[:1].isspace():
                new = " " + new
            if r.text[-1:].isspace() and not new[-1:].isspace():
                new = new + " "
            r.text = new
            stats["changed"] += 1
    whole = "".join(r.text for r in paragraph.runs)
    if found(whole, names, short):                   # a name split across two runs
        runs[0].text = scrub(whole, names, title=title, short=short)
        for r in runs[1:]:
            r.text = ""
        stats["changed"] += 1


def scrub_document(doc, data):
    """Take the carrier names out of a finished python-docx document, in place. Returns a short
    report: {"on": True, "changed": n, "names": [...], "kept": [{"name", "why", "count"}], "missed": [...]}."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    names = Names(data)
    stats = {"changed": 0}
    report = {"on": True, "changed": 0, "names": list(names.carriers) + list(names.extras),
              "kept": [], "missed": []}
    if not names:
        return report
    section, sub = "", ""
    quote_text = []                                  # text of the quote sections, for the report
    forms_cells = []
    for el in list(doc.element.body.iterchildren()):
        if el.tag == _W + "p":
            para = Paragraph(el, doc)
            text = para.text.strip()
            if not text:
                continue
            level = _heading_level(para)
            own = section in _OWN_SECTIONS or bool(_OWN_SUBSECTION.search(sub))
            if level:
                # a coverage section's own title, or a subsection title inside a quote section
                _scrub_paragraph(para, names, True, level == 2 or section not in _OWN_SECTIONS, stats)
                if level == 2:
                    section, sub = para.text.strip().lower(), ""
                else:
                    sub = para.text.strip()
                continue
            was_item = bool(re.match(r"\s*[☐☑]", para.text))
            _scrub_paragraph(para, names, False, not own, stats)
            if was_item and not _LEAD.sub("", para.text).strip():
                el.getparent().remove(el)            # the item was nothing but the name
                continue
            if not own:
                quote_text.append(para.text)
        elif el.tag == _W + "tbl":
            table = Table(el, doc)
            if not table.rows:
                continue
            header = [c.text.strip() for c in table.rows[0].cells]
            own = (section in _OWN_SECTIONS or bool(_OWN_SUBSECTION.search(sub))
                   or any(_OWN_HEADER_CELL.search(h) for h in header if len(h) < 40))
            prose = any(_PROSE_HEADER_CELL.search(h) for h in header) or len(header) == 1
            is_forms = header[:1] == ["Form Number"]
            for r_i, row in enumerate(table.rows):
                for c_i, cell in enumerate(row.cells):
                    had = cell.text.strip()
                    for para in cell.paragraphs:
                        _scrub_paragraph(para, names, not prose, not own, stats)
                    if is_forms and r_i > 0 and c_i == 1 and had and not cell.text.strip():
                        cell.paragraphs[0].runs[0].text = "Carrier form"
                    if not own:
                        quote_text.append(cell.text)
                        if is_forms:
                            forms_cells.append(cell.text)
    for sec in doc.sections:                         # page header and footer: company names only
        for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            try:
                if part.is_linked_to_previous:
                    continue                         # nothing of its own (reading it would add one)
                for para in part.paragraphs:
                    _scrub_paragraph(para, names, False, False, stats)
                for table in part.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for para in cell.paragraphs:
                                _scrub_paragraph(para, names, True, False, stats)
            except Exception:                        # a section without that part
                continue
    report["changed"] = stats["changed"]
    blob = "\n".join(quote_text)
    for k in names.kept:
        n = sum(1 for m in k["rx"].finditer(blob) if m.group(0)[:1].isupper())
        if n:
            report["kept"].append({"name": k["name"], "why": k["why"], "count": n})
    # nothing the patterns know should be left
    left = []
    for el in doc.element.body.iter(_W + "p"):
        text = "".join(t.text or "" for t in el.iter(_W + "t"))
        for hit in found(text, names, short=False):
            left.append(hit)
    for hit in found(blob, names, short=True):
        left.append(hit)
    report["missed"] = sorted(set(left))
    if report["missed"]:
        logger.warning(f"Carrier names: still on the proposal after the pass: {report['missed']}")
    logger.info(f"Carrier names left off the proposal: {report['changed']} place(s) changed; "
                f"names {report['names']}; short names left alone {[k['name'] for k in report['kept']]}")
    return report


def drop_table_column(table, index, give_to=0):
    """Remove one column from a finished table; its width goes to column `give_to`."""
    def _width(tc):
        tcw = tc.find(f"{_W}tcPr/{_W}tcW")
        try:
            return int(tcw.get(_W + "w")) if tcw is not None else 0
        except (TypeError, ValueError):
            return 0

    for row in table.rows:
        cells = row._tr.findall(_W + "tc")
        if index >= len(cells) or give_to >= len(cells) or give_to == index:
            continue
        gone = _width(cells[index])
        keep = cells[give_to]
        tcw = keep.find(f"{_W}tcPr/{_W}tcW")
        if tcw is not None and gone:
            tcw.set(_W + "w", str(_width(keep) + gone))
        row._tr.remove(cells[index])
    grid = table._tbl.find(_W + "tblGrid")
    cols = grid.findall(_W + "gridCol") if grid is not None else []
    if index < len(cols) and give_to < len(cols) and give_to != index:
        try:
            cols[give_to].set(_W + "w", str(int(cols[give_to].get(_W + "w") or 0) + int(cols[index].get(_W + "w") or 0)))
        except (TypeError, ValueError):
            pass
        grid.remove(cols[index])
    return table
