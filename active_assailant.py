"""
active_assailant.py - Active Assailant / Deadly Weapons Protection quotes are their own line
(Dec 22 2026).

Stefan (Dec 22 2026, Cherry Hospitality LLC): "Why didn't active assailant read on the Cherry
upload?" The Beazley Deadly Weapons Protection quote was uploaded with the GL and umbrella
quotes. The model read it (Beazley Excess and Surplus Insurance, Inc., $7,650) and filed it
under Terrorism / TRIA: the extraction prompt had no Active Assailant coverage and its
classification rule sent "terrorism/TRIA/certified acts of terrorism/active assailant" policies
to "terrorism". Two of the quote's own pages (the insurer / named insured page and the list of
endorsements) had also been dropped by the page scorer in favour of the specimen policy wording.

The prompt now has an "active_assailant" coverage and the page scorer keeps Beazley's quote
pages. This pass is the net behind both, and runs after extraction:

  1. find the uploaded file that is a quote for a standalone active assailant policy (Beazley
     Deadly Weapons Protection; any quote titled Active Assailant / Active Shooter that is not a
     terrorism and sabotage policy);
  2. if the model filed it under terrorism or workplace violence, move it to active_assailant;
     if the model left it out and the quote is Beazley's, build the line from the quote;
  3. for a Beazley quote, set what the quote prints: insurer, premium, the limit each event and
     in the aggregate, the deductible, the sublimits of the declarations, the policy form and
     endorsements, the subjectivities;
  4. say on the review screen when the quote is written in another name than the client's.

A terrorism policy that carries an active assailant extension stays a terrorism coverage.
Deterministic and idempotent. Nothing here names the wholesaler.
"""

import logging
import re

logger = logging.getLogger(__name__)

KEY = "active_assailant"
_DWP_RE = re.compile(r"deadly\s+weapons?\s+protection", re.I)
_AA_RE = re.compile(r"\bactive\s+(?:assailant|shooter)\b", re.I)
_TERROR_PRODUCT_RE = re.compile(r"terror\s*shield|terrorism\s+(?:and|&)\s+sabotage|sabotage\s+(?:and|&)\s+terrorism", re.I)
_FILENAME_RE = re.compile(r"\bdwp\b|deadly[\s_-]*weapon|active[\s_-]*(?:assailant|shooter)", re.I)
# Where the model may have filed the quote.
_MISFILED_KEYS = ("terrorism", "workplace_violence")
_AMOUNT = r"(?:USD|US\$|\$)\s*([\d,]+(?:\.\d{2})?)"


def is_beazley_dwp(text):
    t = text or ""
    return bool(re.search(r"beazley", t, re.I)) and len(_DWP_RE.findall(t)) >= 2


def is_active_assailant_quote(text, filename=""):
    """True when the file is a quote for a standalone active assailant policy."""
    t = text or ""
    if not t.strip():
        return False
    head = t[:6000]
    if is_beazley_dwp(t) or _DWP_RE.search(t[:2500]):
        return True
    if _TERROR_PRODUCT_RE.search(head):
        return False                      # a terrorism policy with an active assailant extension
    if _FILENAME_RE.search(filename or "") and _AA_RE.search(t):
        return True
    return bool(_AA_RE.search(t[:1500])) and len(_AA_RE.findall(t)) >= 5


def _money(s):
    try:
        v = float(str(s).replace(",", ""))
    except (TypeError, ValueError):
        return None
    return int(v) if v == int(v) else v


def _fmt(v):
    return f"${v:,.0f}" if float(v) == int(v) else f"${v:,.2f}"


def _flat(text):
    return re.sub(r"\s+", " ", text or "")


def _first_amount(flat, start_rx, stop_rx=None, span=400):
    """First amount after `start_rx` (and before `stop_rx`, when given)."""
    m = re.search(start_rx, flat, re.I)
    if not m:
        return None
    seg = flat[m.end():m.end() + span]
    if stop_rx:
        s = re.search(stop_rx, seg, re.I)
        if s:
            seg = seg[:s.start()]
    a = re.search(_AMOUNT, seg)
    return _money(a.group(1)) if a else None


def _amounts_between(flat, start_rx, stop_rx, span=900):
    m = re.search(start_rx, flat, re.I)
    if not m:
        return []
    seg = flat[m.end():m.end() + span]
    s = re.search(stop_rx, seg, re.I)
    if s:
        seg = seg[:s.start()]
    return [_money(x) for x in re.findall(_AMOUNT, seg)]


# "1. A01863 012024 ed. Nuclear Incident Exclusion Clause-Liability-Direct (Broad) (U.S.A.)"
_ENDT_START = r"\d{1,2}\.\s+[A-Z]\d{4,6}[A-Z]{0,3}\s+\d{6}\s+ed\."
_ENDT_RE = re.compile(r"(\d{1,2})\.\s+([A-Z]\d{4,6}[A-Z]{0,3})\s+(\d{6})\s+ed\.\s+(.+?)(?=\s+" + _ENDT_START
                      + r"|\s+[•·]|\s+QUOTEDEADLY|\s+F\d{5}\s+\d{6}|\s+Dated:|\s+--- Page|\s+Date Issued|$)")


def _endorsements(text):
    """The longest 'Endorsements Effective at Inception' list the text prints (the quote page
    carries all of them; the declarations repeat them over two pages)."""
    best = []
    for m in re.finditer(r"endorsements\s+effective\s+at\s+inception:?", text or "", re.I):
        seg = _flat(text[m.end():m.end() + 2600])
        rows, seen, expect = [], set(), 1
        for e in _ENDT_RE.finditer(seg):
            n = int(e.group(1))
            if n != expect:
                break
            expect += 1
            number = f"{e.group(2)} {e.group(3)} ed."
            title = e.group(4).strip(" .;")
            if number not in seen and title:
                seen.add(number)
                rows.append({"form_number": number, "description": title})
        if len(rows) > len(best):
            best = rows
    return best


def _subjectivities(text):
    """The items under 'Subjectivities:' on the quote page, one per paragraph."""
    m = re.search(r"^[ \t]*Subjectivities:", text or "", re.I | re.M)
    if not m:
        return []
    seg = text[m.end():m.end() + 2500]
    stop = re.search(r"^[ \t]*(?:Comments:|General Information|QUOTEDEADLY|--- Page)", seg, re.I | re.M)
    if stop:
        seg = seg[:stop.start()]
    items, cur = [], []
    for line in seg.split("\n"):
        if line.strip():
            cur.append(line.strip())
        elif cur:
            items.append(" ".join(cur))
            cur = []
    if cur:
        items.append(" ".join(cur))
    return [re.sub(r"\s+", " ", x).strip() for x in items if len(x.strip()) > 8]


def read_beazley_dwp(text):
    """What a Beazley Deadly Weapons Protection quote prints, as coverage fields. Only the fields
    found are returned; the caller keeps the model's value for the rest."""
    if not is_beazley_dwp(text):
        return {}
    flat = _flat(text)
    out = {}
    m = re.search(r"\b(?:Insurer|Insurance Company):\s*(Beazley[A-Za-z ,&.]*?(?:Inc\.|Ltd\.?|Limited|Company|plc|DAC))", flat)
    if not m:
        m = re.search(r"100%\s+(Beazley[A-Za-z ,&.]*?(?:Inc\.|Ltd\.?|Limited|Company))\s+paper", flat)
    if m:
        out["carrier"] = m.group(1).strip()
    if re.search(r"surplus\s+lines?\s+(?:carrier|insurer)|nonadmitted|non-admitted", flat, re.I):
        out["carrier_admitted"] = False
    m = re.search(r"\brated?\s+(A[+-]{0,2}\s*\([A-Za-z ]+\))\s+by\s+A\.?\s?M\.?\s+Best", flat)
    if m:
        out["am_best_rating"] = re.sub(r"\s+", " ", m.group(1))
    # Quote options: the first is the line; any others are noted for the review screen.
    options = []
    parts = re.split(r"Quote Option\s+(\d+)", flat)
    for i in range(1, len(parts) - 1, 2):
        seg = parts[i + 1][:1500]
        prem = re.search(r"100%\s+Premium:\s*" + _AMOUNT, seg)
        each = _first_amount(seg, r"Sum Insured", r"Annual Aggregate|Deductible")
        agg = _first_amount(seg, r"In the Annual Aggregate:?", r"Sublimit|Deductible")
        ded = _first_amount(seg, r"\bDeductible\b", r"Conditions Applicable|Quote Option")
        if prem or each:
            options.append({"option": int(parts[i]), "premium": _money(prem.group(1)) if prem else None,
                            "each_event": each, "aggregate": agg, "deductible": ded})
    if options:
        o = options[0]
        out["options"] = options
        if o["premium"]:
            out["premium"] = o["premium"]
        limits = []
        if o["each_event"]:
            limits.append({"description": "Each Deadly Weapon Event", "limit": _fmt(o["each_event"])})
        if o["aggregate"]:
            limits.append({"description": "Annual Aggregate", "limit": _fmt(o["aggregate"])})
        if limits:
            out["limits"] = limits
        if o["deductible"]:
            out["deductibles"] = [{"description": "Each Deadly Weapon Event", "amount": _fmt(o["deductible"])}]
            out["deductible"] = f"{_fmt(o['deductible'])} each Deadly Weapon Event"
    m = re.search(r"Policy Form\(s\):\s*(F\d{4,6})\s+(\d{6})\s+ed\.", flat)
    if m:
        out["policy_form"] = f"Deadly Weapons Protection Insurance Policy ({m.group(1)} {m.group(2)} ed.)"
    m = re.search(r"Retroactive Date.{0,80}?(\d{1,2}-[A-Za-z]{3}-\d{4})", flat)
    if m:
        out["retroactive_date"] = m.group(1)
    # Sublimits of the declarations (item 5.b). Each row is added only when its amounts are found.
    subs = []
    included = "Included in the Policy Limit"
    if re.search(r"Section A,?\s*Liability", flat) and options and options[0]["each_event"]:
        subs.append({"description": "Liability to Insured Persons (claims made and reported)", "limit": included})
        subs.append({"description": "Property Damage", "limit": included})
    v = _first_amount(flat, r"Section C,?\s*Medical", r"Section D", 500)
    if v:
        subs.append({"description": "Medical Expenses", "limit": f"{_fmt(v)} Each Eligible Person"})
    v = _first_amount(flat, r"Section D,?\s*Accidental", r"Section E", 500)
    if v:
        subs.append({"description": "Accidental Death & Dismemberment", "limit": f"{_fmt(v)} Each Eligible Person"})
    a = _amounts_between(flat, r"Section E,?\s*Crisis", r"Section F")
    if re.search(r"Section E,?\s*Crisis", flat):
        subs.append({"description": "Crisis Management Services", "limit": included})
    if len(a) >= 2:
        subs.append({"description": "Crisis Management - Other Expense Costs at the Insurer's Discretion",
                     "limit": f"{_fmt(a[0])} Each Event / {_fmt(a[1])} Aggregate"})
    if re.search(r"Section F\b", flat) and re.search(r"event responder fees will be in addition", flat, re.I):
        subs.append({"description": "Circumstance (Event Responder Fees)", "limit": "In Addition to the Policy Limit"})
    a = _amounts_between(flat, r"Section G,?\s*Counselling", r"Section H")
    if len(a) >= 3:
        subs.append({"description": "Counselling Services",
                     "limit": f"{_fmt(a[0])} Each Event / {_fmt(a[1])} Each Person / {_fmt(a[2])} Aggregate"})
    a = _amounts_between(flat, r"Section H,?\s*Funeral", r"\b6\.\s*Deductible|Deductible:")
    if len(a) >= 3:
        subs.append({"description": "Funeral Expenses",
                     "limit": f"{_fmt(a[0])} Each Event / {_fmt(a[1])} Each Deceased Person / {_fmt(a[2])} Aggregate"})
    m = re.search(r"Business Interruption Extension Endorsement\s*[•·]?\s*Each and Every Loss Occurrence Limit:\s*"
                  r"(?:Option-?\s*\d+\s*)?" + _AMOUNT, flat)
    if m:
        subs.append({"description": "Business Interruption Extension", "limit": f"{_fmt(_money(m.group(1)))} Each Event"})
    if len(subs) >= 4:
        out["additional_coverages"] = subs
    forms = _endorsements(text)
    if forms:
        pf = re.search(r"Policy Form\(s\):\s*(F\d{4,6})\s+(\d{6})\s+ed\.", flat)
        if pf:
            forms = [{"form_number": f"{pf.group(1)} {pf.group(2)} ed.",
                      "description": "Deadly Weapons Protection Insurance Policy"}] + forms
        out["forms_endorsements"] = forms
    subj = _subjectivities(text)
    if subj:
        out["subjectivities"] = subj
    m = re.search(r"Named Insured:\s*(.+?)\s+(?:and as stated|Principal Address|\d+\.\s)", flat)
    if not m:
        m = re.search(r"\bRE:\s*(.+?)\s+INSURANCE QUOTE", flat)
    if m:
        out["quote_named_insured"] = m.group(1).strip(" ,.")
    return out


_NAME_NOISE = {"llc", "inc", "corp", "corporation", "company", "co", "ltd", "lp", "llp", "the", "and", "of", "dba",
               "hotel", "hotels", "hospitality", "management", "group", "partners", "holdings", "properties"}


def _name_words(name):
    return {w for w in re.findall(r"[a-z0-9]+", str(name or "").lower()) if w not in _NAME_NOISE and len(w) > 1}


def _reference_names(data, quote, items):
    """The names the quote's Named Insured is held against: the client name typed on the upload
    screen, and any name of the proposal that another uploaded file also carries. A name that
    only this quote supplies (the model can add the quote's own Named Insured to the list) is
    not evidence that the quote is in the client's name."""
    ci = data.get("client_info") if isinstance(data.get("client_info"), dict) else {}
    others = " ".join(str(it.get("text") or "") for it in (items or [])
                      if isinstance(it, dict) and it is not quote).lower()
    refs = []
    typed = str(data.get("client_name") or "").strip()
    if typed:
        refs.append(typed)
    listed = [ci.get("named_insured"), ci.get("dba")]
    for k in ("named_insureds", "additional_named_insureds"):
        for n in (data.get(k) or []):
            listed.append(n.get("name") if isinstance(n, dict) else n)
    for n in listed:
        n = str(n or "").strip()
        if len(n) > 3 and n not in refs and n.lower() in others:
            refs.append(n)
    return refs


def _has_detail(cov):
    return isinstance(cov, dict) and bool(cov.get("carrier") or cov.get("premium") or cov.get("total_premium")
                                          or cov.get("limits") or cov.get("coverage_limits"))


def _carrier_word(cov):
    for w in re.findall(r"[a-z]+", str(cov.get("carrier") or "").lower()):
        if w not in ("the", "insurance", "company", "of", "and", "inc", "excess", "surplus", "lines", "specialty"):
            return w
    return ""


def _from_this_quote(cov, text, facts):
    """Is this coverage (filed under another line) the active assailant quote's own?"""
    if not _has_detail(cov):
        return False
    low = (text or "").lower()
    word = _carrier_word(cov)
    carrier_ok = bool(word) and word in low
    prem = cov.get("premium") or cov.get("total_premium")
    prem_ok = False
    try:
        if prem:
            p = float(prem)
            prem_ok = (facts.get("premium") == p) or bool(re.search(r"(?:USD|\$)\s*" + re.escape(f"{p:,.0f}") + r"\b", text))
    except (TypeError, ValueError):
        prem_ok = False
    wording = " ".join(str(r.get("description") if isinstance(r, dict) else r)
                       for r in (cov.get("limits") or cov.get("coverage_limits") or []))
    wording_ok = bool(_DWP_RE.search(wording) or re.search(r"deadly weapon", wording, re.I))
    if not str(cov.get("carrier") or "").strip():
        return prem_ok or wording_ok
    return carrier_ok and (prem_ok or wording_ok)


def _same_quote(a, b):
    """Two coverages that carry the same carrier word and the same premium."""
    pa, pb = a.get("premium") or a.get("total_premium"), b.get("premium") or b.get("total_premium")
    try:
        same_premium = bool(pa) and bool(pb) and float(pa) == float(pb)
    except (TypeError, ValueError):
        same_premium = False
    wa, wb = _carrier_word(a), _carrier_word(b)
    return same_premium and (not wa or not wb or wa == wb)


_FILL_ALWAYS = ("limits", "deductibles", "deductible", "additional_coverages",
                "subjectivities", "policy_form", "retroactive_date", "carrier_admitted")


def _form_key(row):
    n = row.get("form_number") if isinstance(row, dict) else row
    return re.sub(r"[^a-z0-9]", "", re.sub(r"\bed\.?$", "", str(n or "").lower().strip()))


def _merge_forms(read, had):
    """The forms the quote lists, then any the model returned that the list read here lacks
    (the declarations repeat the list over two pages, and a page can be missing from the text)."""
    out, seen = [], set()
    for row in list(read) + [r for r in (had or []) if isinstance(r, dict)]:
        k = _form_key(row)
        title = re.sub(r"[^a-z0-9]", "", str(row.get("description") or "").lower())
        if (k and k in seen) or (not k and (not title or title in seen)):
            continue
        seen.add(k or title)
        if k:
            seen.add(k[:-6] if len(k) > 8 and k[-6:].isdigit() else k)   # "a01863012024" and "a01863"
        out.append(row)
    return out


def _apply_facts(cov, facts):
    """Put what the quote prints on the coverage. Returns the names of the fields set."""
    done = []
    for k in _FILL_ALWAYS:
        if k in facts and cov.get(k) != facts[k]:
            cov[k] = facts[k]
            done.append(k)
    if facts.get("forms_endorsements"):
        merged = _merge_forms(facts["forms_endorsements"], cov.get("forms_endorsements"))
        if merged != cov.get("forms_endorsements"):
            cov["forms_endorsements"] = merged
            done.append("forms_endorsements")
    if facts.get("carrier") and str(cov.get("carrier") or "").strip().lower() != facts["carrier"].lower():
        cov["carrier"] = facts["carrier"]
        done.append("carrier")
    if facts.get("am_best_rating") and str(cov.get("am_best_rating") or "").strip().lower() in ("", "n/a", "na", "not stated"):
        cov["am_best_rating"] = facts["am_best_rating"]
    if facts.get("premium") and not cov.get("premium"):
        cov["premium"] = facts["premium"]
        done.append("premium")
    if cov.get("premium") and not cov.get("total_premium"):
        cov["total_premium"] = cov["premium"]
    # Terrorism-shaped leftovers have no place on this line.
    for k in ("liability_extension", "coverage_limits"):
        if k in cov and (k != "coverage_limits" or "limits" in facts):
            cov.pop(k, None)
    if "limits" in facts:
        trigger = "Claims made and reported"
        if facts.get("retroactive_date"):
            trigger += f"; retroactive date {facts['retroactive_date']}"
        cov["summary_rows"] = [{"label": "Liability to Insured Persons (Section A)", "value": trigger}]
    return done


def run_active_assailant_pass(data, items=None):
    """Runs after extraction. Returns the review-screen notes (also appended to data['warnings'])."""
    notes = []
    covs = data.get("coverages") if isinstance(data, dict) else None
    if not isinstance(covs, dict):
        return notes
    quote = None
    for it in items or []:
        if isinstance(it, dict) and is_active_assailant_quote(it.get("text") or "", it.get("filename") or ""):
            quote = it
            break
    if quote is None:
        return notes
    text, fname = quote.get("text") or "", str(quote.get("filename") or "")
    facts = read_beazley_dwp(text)
    cov = covs.get(KEY) if _has_detail(covs.get(KEY)) else None
    if cov is None:
        for key in _MISFILED_KEYS:
            cand = covs.get(key)
            if isinstance(cand, dict) and _from_this_quote(cand, text, facts):
                cov = covs.pop(key)
                covs[KEY] = cov
                label = "Terrorism / TRIA" if key == "terrorism" else key.replace("_", " ").title()
                notes.append(f"Active Assailant: '{fname}' is an active assailant (deadly weapons protection) quote. "
                             f"It was read as {label} and has been moved to its own Active Assailant line.")
                logger.info(f"Active assailant: moved '{key}' to '{KEY}' ({fname})")
                break
    else:
        # The same quote read twice: once as its own line, once under another.
        for key in _MISFILED_KEYS:
            cand = covs.get(key)
            if isinstance(cand, dict) and _from_this_quote(cand, text, facts) and _same_quote(cand, cov):
                covs.pop(key)
                label = "Terrorism / TRIA" if key == "terrorism" else key.replace("_", " ").title()
                notes.append(f"Active Assailant: '{fname}' had also been read as {label}; that copy was removed.")
                logger.info(f"Active assailant: removed the duplicate '{key}' ({fname})")
    if cov is None and facts.get("carrier") and facts.get("premium"):
        cov = {"carrier": facts["carrier"], "premium": facts["premium"], "total_premium": facts["premium"]}
        covs[KEY] = cov
        notes.append(f"Active Assailant: '{fname}' was not returned by the extraction; the line was built from "
                     f"the quote ({facts['carrier']}, {_fmt(facts['premium'])}). Check it against the quote.")
        logger.info(f"Active assailant: built '{KEY}' from the quote text ({fname})")
    if cov is None:
        notes.append(f"REVIEW REQUIRED - '{fname}' looks like an active assailant quote but no Active Assailant "
                     f"coverage could be read from it. Add it on the review screen.")
    else:
        if not cov.get("_source_file"):
            cov["_source_file"] = fname
        if facts:
            done = _apply_facts(cov, facts)
            if done:
                logger.info(f"Active assailant [{fname}]: set from the quote: {done}")
            extra = [o for o in facts.get("options", [])[1:] if o.get("premium")]
            if extra:
                notes.append("Active Assailant: the quote also prints " + "; ".join(
                    f"Option {o['option']} ({_fmt(o['each_event']) if o['each_event'] else 'limit not read'} "
                    f"for {_fmt(o['premium'])})" for o in extra) + ". The proposal shows Option 1.")
        # A quote written in another name than the client's
        qn = facts.get("quote_named_insured")
        names = _reference_names(data, quote, items)
        if qn and names:
            qw = _name_words(qn)
            if qw and not any(qw & _name_words(n) for n in names) and not any(
                    n.lower() in text.lower() for n in names if len(n) > 5):
                notes.append(f"REVIEW REQUIRED - the active assailant quote '{fname}' names {qn} as Named Insured; "
                             f"{names[0]} does not appear on it. Confirm the named insured before binding.")
    ws = data.get("warnings")
    if not isinstance(ws, list):
        ws = [ws] if isinstance(ws, str) and ws.strip() else []
    notes = [n for n in notes if n not in ws]          # the pass runs twice in one extraction
    if notes:
        data["warnings"] = ws + notes
    return notes
