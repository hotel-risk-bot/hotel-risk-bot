"""Liquor Liability as its own line when a Southlake package quote prints it as its own part.

Why this exists (Downtown Ocala LLC, Dec 22 2026):
The Southlake (Futuristic Underwriters) package quote prints two coverage parts, each with its
own declarations, premium and total:

    Total General Liability Premium   $67,078.00        TOTAL WITH FEE AND TAX  $70,411.77
    Total Liquor Liability Premium     $6,096.00        TOTAL WITH FEE AND TAX   $6,398.97
    Total Package Premium             $73,174.00        Total Package Cost      $78,060.75

The model put the whole package on the General Liability line on every run (seven runs, both
models): liquor limits in the GL limits table, the liquor deductible in the GL deductibles, the
liquor class (58177, $450,000 liquor receipts) among the GL rating classes, the liquor forms in
the GL forms list. The proposal had no Liquor Liability line, and Stefan added one by hand
($6,096.00, no carrier). Stefan, Dec 22 2026: show it as its own line.

What it does, on a GL coverage from a carrier in _LIQUOR_SPLIT_CARRIERS whose quote file prints
a package of exactly a general liability part and a liquor liability part:

  * creates coverages["liquor_liability"] with the liquor part's printed premium and its own
    all-in total (premium + its stamping fee and surplus lines tax);
  * moves out of the GL coverage what belongs to the liquor part: the liquor limit rows, the
    liquor deductible, the liquor rating class, and the forms the quote's Schedule of Forms
    lists under coverage line "Liquor Liability";
  * fills from the quote's own text whatever the extraction did not carry (the "LIQUOR
    LIABILITY LIMITS" line, the "Schedule of Classes (Liquor Liability)" page).

premium_reconcile.run_premium_reconciliation then takes the liquor line out of the GL figures:
GL keeps the package's broker fee and the lines still add up to Total Package Cost
(GL $67,787.78 + Liquor $6,398.97 + EPLI $3,874.00 = $78,060.75).

Nothing happens when a liquor coverage already exists, when the quote prints no such package,
or for other carriers. No model call. Runs from premium_reconcile.run_premium_pass, after the
EPLI split and before the printed-figure reconciliation.
"""
import logging
import re

logger = logging.getLogger(__name__)

# Carriers whose package quotes carry a liquor liability part Stefan wants as its own line.
_LIQUOR_SPLIT_CARRIERS = ("southlake",)

_LIQUOR_RE = re.compile(r"\bliquor\b", re.IGNORECASE)
_PAGE_SPLIT_RE = re.compile(r"^--- Page (\d+) ---\s*$", re.M)
_LIMITS_HEAD_RE = re.compile(r"^\s*liquor\s+liability\s+limits\b", re.IGNORECASE)
_EACH_RE = re.compile(r"each\s+common\s+cause(?:\s+limit)?\s*:?\s*\$\s?([\d,]+)", re.IGNORECASE)
_AGG_RE = re.compile(r"aggregate(?:\s+limit)?\s*:?\s*\$\s?([\d,]+)", re.IGNORECASE)
_DED_RE = re.compile(r"deductible\s*:?\s*\$\s?([\d,]+)\s*([A-Za-z][A-Za-z ]{0,28})?", re.IGNORECASE)
_CLASS_HEAD_RE = re.compile(r"^\s*schedule\s+of\s+classes\s*\(\s*liquor\s+liability\s*\)\s*$", re.IGNORECASE)
# "Primary    58177 - Hotels/Motels                                   450,000           $ 6,096.00"
_CLASS_ROW_RE = re.compile(
    r"^\s*(?P<loc>\S.*?)\s+(?P<code>\d{5})\s*-\s*(?P<desc>.+?)\s+(?P<exp>\d[\d,]{3,}(?:\.\d\d)?)"
    r"\s+\$?\s*(?P<prem>\d[\d,]*(?:\.\d\d)?)\s*$")
_FORMS_HEAD_RE = re.compile(r"form\s+name\s+edition\s+form\s+description\s+coverage\s+line", re.IGNORECASE)
# "CG 00 33            04/13     Liquor Liability Coverage Form                            Liquor Liability"
_FORM_ROW_RE = re.compile(
    r"^\s*(?P<name>\S.*?)\s{2,}(?P<ed>\d{2}/\d{2})\s{2,}(?P<desc>.+?)\s{2,}"
    r"(?P<line>General Liability|Liquor Liability|Interline)\s*$", re.IGNORECASE)


def _squash(s):
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def _num(v):
    m = re.search(r"-?[\d,]+(?:\.\d+)?", str(v if v is not None else ""))
    if not m:
        return 0.0
    try:
        return float(m.group(0).replace(",", ""))
    except ValueError:
        return 0.0


def _pages(text):
    marks = list(_PAGE_SPLIT_RE.finditer(text or ""))
    if not marks:
        return (text or "").split("\f")
    return [text[m.end():(marks[i + 1].start() if i + 1 < len(marks) else len(text))]
            for i, m in enumerate(marks)]


def liquor_part(ff):
    """(liquor premium entry, its all-in total or None) when the file prints a package made of
    exactly a general liability part and a liquor liability part, each a printed premium, with a
    printed all-in total for the package. None otherwise."""
    from premium_reconcile import _component_base, _NOT_INCLUDED_RE
    for a in ff.amounts:
        if a["kind"] != "P" or ff.own_total(a["value"]) is None:
            continue
        for b in ff.blocks(a["value"]):
            if not all(e["kind"] == "P" for e in b):
                continue
            bases = [_component_base(e) for e in b]
            if sorted(bases, key=str) == ["general_liability", "liquor_liability"]:
                e = b[bases.index("liquor_liability")]
                if _NOT_INCLUDED_RE.search(e.get("context") or ""):
                    continue     # printed as optional / if elected: not bought, not a line
                return e, ff.own_total(e["value"])
    return None


def read_liquor_terms(text):
    """Limits and deductible from the quote's "LIQUOR LIABILITY LIMITS" line(s).
    Returns ([{"description", "limit"}], deductible text or "")."""
    lines = (text or "").splitlines()
    for i, ln in enumerate(lines):
        if not _LIMITS_HEAD_RE.match(ln):
            continue
        each = agg = ded = ""
        for row in lines[i:i + 4]:          # the heading's own line, then the values under it
            m = _EACH_RE.search(row)
            if m and not each:
                each = "$" + m.group(1)
            m = _AGG_RE.search(row)
            if m and not agg:
                agg = "$" + m.group(1)
            m = _DED_RE.search(row)
            if m and not ded:
                basis = re.sub(r"\s+", " ", (m.group(2) or "")).strip()
                ded = ("$" + m.group(1) + (" " + basis if basis else "")).strip()
        limits = []
        if each:
            limits.append({"description": "Each Common Cause Limit", "limit": each})
        if agg:
            limits.append({"description": "Aggregate Limit", "limit": agg})
        if limits or ded:
            return limits, ded
    return [], ""


def read_liquor_classes(text):
    """Rows of the "Schedule of Classes (Liquor Liability)" page(s)."""
    rows, seen = [], set()
    for page in _pages(text):
        lines = [ln for ln in page.splitlines() if ln.strip()]
        if not lines or not _CLASS_HEAD_RE.match(lines[0]):
            continue
        for ln in lines[1:]:
            m = _CLASS_ROW_RE.match(ln)
            if not m:
                continue
            key = (m.group("code"), _squash(m.group("exp")))
            if key in seen:
                continue
            seen.add(key)
            rows.append({"location": re.sub(r"\s+", " ", m.group("loc")).strip(),
                         "class_code": m.group("code"),
                         "classification": re.sub(r"\s+", " ", m.group("desc")).strip(),
                         "exposure": m.group("exp"), "premium": m.group("prem")})
    return rows


def read_liquor_forms(text):
    """Forms the quote's Schedule of Forms lists under coverage line "Liquor Liability":
    [{"name", "edition", "description"}]. A description that wraps onto the next line is joined."""
    out, seen = [], set()
    for page in _pages(text):
        if not _FORMS_HEAD_RE.search(page):
            continue
        last = None
        for ln in page.splitlines():
            if not ln.strip():
                continue
            m = _FORM_ROW_RE.match(ln)
            if m:
                last = None
                if m.group("line").lower().startswith("liquor"):
                    row = {"name": re.sub(r"\s+", " ", m.group("name")).strip(), "edition": m.group("ed"),
                           "description": re.sub(r"\s+", " ", m.group("desc")).strip()}
                    key = (_squash(row["name"]), row["edition"])
                    if key not in seen:
                        seen.add(key)
                        out.append(row)
                        last = row
                continue
            # a wrapped description: indented text under a liquor row, no edition of its own
            if last is not None and ln[:1].isspace() and not re.search(r"\d{2}/\d{2}", ln) \
                    and not _FORMS_HEAD_RE.search(ln) and len(ln.strip()) <= 60:
                last["description"] = (last["description"] + " " + re.sub(r"\s+", " ", ln).strip()).strip()
            else:
                last = None
    return out


def _is_same_form(form_number, row):
    """A forms-list entry and a Schedule of Forms row are the same form: same name, and the
    entry carries no other edition ("CG 00 33", "CG 00 33 04/13", "CG0033 0413")."""
    have, name = _squash(form_number), _squash(row["name"])
    if not name or not have.startswith(name):
        return False
    rest = have[len(name):]
    return rest in ("", _squash(row["edition"]))


def _interline_forms(text, gl_forms):
    """Copies of the policy-wide forms (coverage line "Interline") for the liquor section, in the
    schedule's order. The forms audit gives Interline rows to every coverage on a package
    policy; a liquor line made here gets the same."""
    try:
        from forms_schedule_audit import parse_forms_schedule, schedule_is_tagged, _compact
    except Exception:
        return []
    rows = parse_forms_schedule(text)
    if not schedule_is_tagged(rows):
        return []
    out = []
    for row in rows:
        if row.get("lob") != "interline":
            continue
        c = _compact(row["form_number"])
        if not c:
            continue
        match = None
        for f in gl_forms:
            if not isinstance(f, dict):
                continue
            h = _compact(f.get("form_number"))
            if h and (h == c or (len(h) >= 6 and len(c) >= 6 and (h.startswith(c) or c.startswith(h)))):
                match = f
                break
        out.append({"form_number": (match or row).get("form_number", ""),
                    "description": (match or row).get("description", "")})
    return out


def _strip_prefix(desc):
    out = re.sub(r"^\s*liquor(?:\s+liability)?\s*[-\u2013:]\s*", "", str(desc or ""), flags=re.IGNORECASE).strip()
    return out or str(desc or "").strip()


def _move(rows, pred):
    """(kept, moved) of a list of dict rows."""
    kept, moved = [], []
    for r in rows if isinstance(rows, list) else []:
        (moved if isinstance(r, dict) and pred(r) else kept).append(r)
    return kept, moved


def split_embedded_liquor(data, items):
    """Create the Liquor Liability coverage out of a Southlake package's GL coverage.
    Returns the keys created."""
    import premium_reconcile as pr
    made = []
    covs = data.get("coverages") if isinstance(data, dict) else None
    if not isinstance(covs, dict):
        return made
    if any(pr._base_key(k) == "liquor_liability" and isinstance(c, dict) for k, c in covs.items()):
        return made          # a liquor line already exists: the premium check places it
    files = pr._items_to_files(items)
    for gl_key in [k for k in list(covs) if pr._base_key(k) == "general_liability"]:
        gl = covs.get(gl_key)
        if not isinstance(gl, dict):
            continue
        carrier = str(gl.get("carrier") or "")
        if not any(c in carrier.lower() for c in _LIQUOR_SPLIT_CARRIERS):
            continue
        for ff in files:
            if gl_key not in pr._attributed(covs, ff):
                continue
            part = liquor_part(ff)
            if part is None:
                continue
            entry, own_total = part
            premium = round(entry["value"], 2)
            total = round(own_total, 2) if own_total and own_total >= premium else premium

            # limits: the GL rows that name liquor, else the quote's own line
            text_limits, text_ded = read_liquor_terms(ff.text)
            gl_limits, moved_limits = _move(gl.get("limits"), lambda r: bool(_LIQUOR_RE.search(str(r.get("description") or ""))))
            gl_addl, moved_addl = _move(
                gl.get("additional_coverages"),
                lambda r: bool(re.match(r"\s*liquor\b", str(r.get("description") or ""), re.I))
                and not re.search(r"exclu|not\s+covered", str(r.get("limit") or ""), re.I))
            limits = [{"description": _strip_prefix(r.get("description")), "limit": r.get("limit", "")} for r in moved_limits]
            limits += [{"description": _strip_prefix(r.get("description")), "limit": r.get("limit", "")}
                       for r in moved_addl if str(r.get("limit") or "").strip()]
            if not limits:
                limits = text_limits

            # deductible
            gl_deds, moved_deds = _move(gl.get("deductibles"), lambda r: bool(_LIQUOR_RE.search(str(r.get("description") or ""))))
            deds = [{"description": "Liquor Liability", "amount": r.get("amount", "")} for r in moved_deds
                    if str(r.get("amount") or "").strip()]
            if not deds:
                for r in moved_addl:
                    if str(r.get("deductible") or "").strip():
                        deds.append({"description": "Liquor Liability", "amount": r["deductible"]})
                        break
            if not deds and text_ded:
                deds = [{"description": "Liquor Liability", "amount": text_ded}]

            # rating class: by the codes on the quote's liquor schedule, else by its wording, else
            # the one class whose premium is the liquor premium
            text_classes = read_liquor_classes(ff.text)
            codes = {r["class_code"] for r in text_classes}

            def _is_liquor_class(r):
                if codes and str(r.get("class_code") or "").strip() in codes:
                    return True
                return bool(_LIQUOR_RE.search(str(r.get("classification") or "")))
            gl_classes, moved_classes = _move(gl.get("schedule_of_classes"), _is_liquor_class)
            if not moved_classes and not codes:
                gl_classes, moved_classes = _move(
                    gl.get("schedule_of_classes"),
                    lambda r: _num(r.get("premium")) > 0 and abs(_num(r.get("premium")) - premium) <= 1.0)
            classes = moved_classes or [dict(r) for r in text_classes]

            # forms the quote lists under coverage line "Liquor Liability"
            form_rows = read_liquor_forms(ff.text)
            gl_forms = gl.get("forms_endorsements") if isinstance(gl.get("forms_endorsements"), list) else []
            kept_forms, forms = [], []
            taken = set()
            for f in gl_forms:
                hit = None
                if isinstance(f, dict):
                    for i, row in enumerate(form_rows):
                        if i not in taken and _is_same_form(f.get("form_number"), row):
                            hit = i
                            break
                if hit is None:
                    kept_forms.append(f)
                else:
                    taken.add(hit)
                    f = dict(f)
                    have_desc = str(f.get("description") or "")
                    read_desc = form_rows[hit]["description"]
                    if (f.get("schedule_verified") or not have_desc.strip()
                            or ("liquor liability" in have_desc.lower() and "liquor liability" not in read_desc.lower())):
                        # a wrapped title picks up the Line column: "(For Use With Liquor Liability Liquor Policies)"
                        f["description"] = read_desc
                    forms.append(f)
            forms.sort(key=lambda f: next((i for i, row in enumerate(form_rows)
                                           if _is_same_form(f.get("form_number"), row)), len(form_rows)))
            for i, row in enumerate(form_rows):
                if i not in taken:
                    forms.append({"form_number": f"{row['name']} {row['edition']}", "description": row["description"]})
            if not form_rows:      # no coverage-line column on this quote: go by the description
                kept_forms, forms = _move(gl_forms, lambda r: bool(_LIQUOR_RE.search(str(r.get("description") or ""))))
            forms += _interline_forms(ff.text, kept_forms)

            # write
            if isinstance(gl.get("limits"), list):
                gl["limits"] = gl_limits
            if isinstance(gl.get("additional_coverages"), list):
                gl["additional_coverages"] = gl_addl
            if isinstance(gl.get("deductibles"), list):
                gl["deductibles"] = gl_deds
            if isinstance(gl.get("schedule_of_classes"), list):
                gl["schedule_of_classes"] = gl_classes
            if isinstance(gl.get("forms_endorsements"), list):
                gl["forms_endorsements"] = kept_forms
            covs["liquor_liability"] = {
                "carrier": carrier,
                "carrier_admitted": gl.get("carrier_admitted", False),
                "am_best_rating": gl.get("am_best_rating", ""),
                "premium": premium,
                "taxes_fees": round(total - premium, 2),
                "total_premium": total,
                "limits": limits,
                "deductibles": deds,
                "schedule_of_classes": classes,
                "forms_endorsements": forms,
                "subjectivities": [],
                "policy_period": gl.get("policy_period", ""),
                "_source_file": ff.fname,
                "embedded_in": gl_key,
            }
            logger.info(f"Liquor split: created liquor_liability from {gl_key} ({carrier}) premium {premium} "
                        f"total {total}, limits {len(limits)}, deductibles {len(deds)}, classes {len(classes)}, "
                        f"forms {len(forms)} (GL keeps {len(kept_forms)})")
            ws = data.get("warnings")
            if isinstance(ws, list):   # "liquor liability is carried inside ... general liability" is now stale
                data["warnings"] = [w for w in ws if not (
                    isinstance(w, str) and w.startswith("Coverage check") and " liquor liability is carried inside" in w)]
            made.append("liquor_liability")
            return made
    return made
