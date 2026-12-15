"""Commercial auto: every vehicle and every rated driver printed on the quote reaches the proposal.

Why (Dec 15 2026, Murphco of Florida / Progressive): the proposal listed 1 of the quote's 6
vehicles and none of its 19 rated drivers.
  * Progressive's quote extracts with a 64-space left margin on every line (6 pages, about
    43,000 characters) and its Auto coverage schedule is the last thing in the file. With six quotes uploaded the
    file's share of the model's input ended between the first vehicle and the second.
  * The extraction template had no drivers field and the proposal had no driver table, so
    rated drivers were dropped on every auto quote.

This pass re-reads the auto quote's own text (the whole of it, never the truncated copy the
model saw), parses the vehicle schedule and the rated driver table, and fills in whatever is
missing. It only adds: a vehicle or driver the extraction already holds is left as it is.

Dates of birth are read past and never stored (Stefan, Dec 15 2026: the proposal shows a
driver's name and points only).
"""
import logging
import re

logger = logging.getLogger(__name__)

AUTO_KEYS = ("commercial_auto", "commercial_auto_alt_1", "business_auto", "auto")

_VIN_RE = re.compile(r"\b([A-HJ-NPR-Z0-9]{17})\b")
_VIN_LABEL_RE = re.compile(r"\bVIN\b\s*[:#]?\s*([A-HJ-NPR-Z0-9]{17})\b", re.I)
# "2014 TOYOTA 4RUNNER Actual Cash Value (plus ...)", "1.   2026 FORD TRANSIT  Stated Amount ..."
_YMM_RE = re.compile(
    r"\b((?:19[6-9]|20[0-4])\d)\s+([A-Za-z][A-Za-z\-]{1,18})\s+(.+?)"
    r"(?=\s{2,}|\s+(?:Actual Cash Value|Stated Amount|Agreed Value|ACV\b|VIN\b)|\s*\(|\s*$)", re.I)
_GARAGE_ZIP_RE = re.compile(r"Garag(?:ing|e)\s+Zip(?:\s+Code)?\s*:?\s*(\d{5})", re.I)

_DRIVER_HEADER_RE = re.compile(
    r"^\s*(?:rated\s+drivers?|schedule\s+of\s+drivers?|drivers?\s+schedule|driver\s+information|"
    r"listed\s+drivers?|drivers?\s+list|driver\s+listing)\s*:?\s*$", re.I)
# The table ends at the next section of the quote.
_DRIVER_END_RE = re.compile(
    r"^\s*(?:drive\s+other\s+car|schedule\s+of\s+listed\s+individuals|outline\s+of\s+coverage|"
    r"auto\s+coverage\s+schedule|vehicle\s+schedule|schedule\s+of\s+(?:covered\s+)?autos|"
    r"premium\s+discounts|coverages?\s*$|forms?\s+(?:and|&)\s+endorsements)", re.I)
_DOB = r"\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4}"
_DRIVER_ROW_RE = re.compile(
    r"^\s*(?:\d{1,2}[.)]\s+)?(?P<name>[A-Za-z][A-Za-z.,'\- ]{2,60}?)\s+(?P<dob>" + _DOB + r")"
    r"(?:\s+(?P<points>\d{1,2})\b)?(?P<rest>.*)$")
_NAME_STOP = {"name", "date", "birth", "points", "page", "policy", "effective", "expiration", "quote"}


def _clean_name(raw):
    name = " ".join(str(raw or "").replace(",", ", ").split()).strip(" ,.-")
    if not name or len(name) < 4 or " " not in name:
        return ""
    if any(w.lower().strip(".,") in _NAME_STOP for w in name.split()):
        return ""
    if name.isupper():
        name = re.sub(r"[A-Za-z]+", lambda m: m.group(0).capitalize(), name)
    return name


def parse_rated_drivers(text):
    """[{name, points}] from a quote's rated driver table, in the quote's order."""
    out, seen = [], set()
    lines = (text or "").splitlines()
    i, n = 0, len(lines)
    while i < n:
        if not _DRIVER_HEADER_RE.match(lines[i]):
            i += 1
            continue
        j, quiet = i + 1, 0
        while j < n:
            ln = lines[j]
            if _DRIVER_END_RE.match(ln) or _DRIVER_HEADER_RE.match(ln):
                break
            m = _DRIVER_ROW_RE.match(ln)
            name = _clean_name(m.group("name")) if m else ""
            if name:
                quiet = 0
                key = re.sub(r"[^a-z]", "", name.lower())
                if key not in seen:
                    seen.add(key)
                    row = {"name": name}
                    if m.group("points") is not None:
                        row["points"] = m.group("points")
                    out.append(row)
            elif ln.strip() and re.search(r"[A-Za-z]{3}", ln):
                quiet += 1
                # column headings and the declaration sit above the rows; long runs of other
                # text after rows have started mean the table is over
                if out and quiet > 6:
                    break
            j += 1
        i = j
    return out


def parse_vehicle_schedule(text):
    """[{year, make, model, vin, garage_location}] for every VIN the quote prints."""
    out, seen = [], set()
    lines = (text or "").splitlines()
    for idx, ln in enumerate(lines):
        for m in (_VIN_LABEL_RE.finditer(ln) if _VIN_LABEL_RE.search(ln) else _VIN_RE.finditer(ln)):
            vin = m.group(1).upper()
            # a VIN has letters and digits; a 17-character word or number is not one
            if vin in seen or not (re.search(r"[A-Z]", vin) and len(re.findall(r"\d", vin)) >= 3):
                continue
            ymm = None
            before = ln[:m.start()]
            cands = [before] + [lines[k] for k in range(idx - 1, max(-1, idx - 4), -1)]
            for c in cands:
                mm = None
                for mm in _YMM_RE.finditer(c or ""):
                    pass
                if mm:
                    ymm = mm
                    break
            if not ymm and not _VIN_LABEL_RE.search(ln):
                continue          # an unlabeled 17-character token with no vehicle beside it
            seen.add(vin)
            row = {"year": ymm.group(1) if ymm else "", "make": ymm.group(2).strip() if ymm else "",
                   "model": " ".join(ymm.group(3).split()).strip(" -,") if ymm else "", "vin": vin}
            if row["make"] and row["make"].isupper() and len(row["make"]) > 3:
                row["make"] = "-".join(p.capitalize() for p in row["make"].split("-"))
            z = _GARAGE_ZIP_RE.search(ln) or _GARAGE_ZIP_RE.search(lines[idx + 1] if idx + 1 < len(lines) else "")
            if z:
                row["garage_location"] = z.group(1)
            out.append(row)
    return out


def _vin_of(v):
    return re.sub(r"[^A-Z0-9]", "", str((v or {}).get("vin", "") if isinstance(v, dict) else "").upper())


def _driver_key(d):
    name = d.get("name", "") if isinstance(d, dict) else str(d or "")
    return re.sub(r"[^a-z]", "", str(name).lower())


def _pick_auto_text(cov, items):
    """The text of the file this auto coverage came from: the one that names its carrier and
    prints the most VINs."""
    carrier = re.sub(r"[^a-z ]", "", str(cov.get("carrier", "") or "").lower()).split()
    lead = carrier[0] if carrier else ""
    best, best_score = None, 0
    for it in items or []:
        text = it.get("text", "") or ""
        if not text:
            continue
        low = text.lower()
        vins = len({m.group(1) for m in _VIN_LABEL_RE.finditer(text)})
        score = vins * 10 + (5 if re.search(r"commercial auto|business auto|auto coverage schedule|rated drivers", low) else 0)
        if lead and (lead in low or lead in str(it.get("filename", "")).lower()):
            score += 20
        elif lead:
            score -= 15
        if score > best_score:
            best, best_score = it, score
    return best if best_score >= 10 else None


def run_auto_schedule_audit(data, items):
    """Fill each auto coverage's vehicle_schedule and drivers from its own quote. Returns notes."""
    notes = []
    covs = (data or {}).get("coverages") or {}
    for key in list(covs):
        if not (key in AUTO_KEYS or key.startswith("commercial_auto")):
            continue
        cov = covs.get(key)
        if not isinstance(cov, dict) or not cov.get("carrier"):
            continue
        src = _pick_auto_text(cov, items)
        if not src:
            continue
        text = src.get("text", "")
        vehicles, drivers = parse_vehicle_schedule(text), parse_rated_drivers(text)
        audit = {"source_file": src.get("filename", ""), "quote_vehicles": len(vehicles),
                 "quote_drivers": len(drivers), "vehicles_added": 0, "drivers_added": 0}

        if vehicles:
            have = cov.get("vehicle_schedule")
            have = [v for v in have if isinstance(v, dict)] if isinstance(have, list) else []
            by_vin = {_vin_of(v): v for v in have if _vin_of(v)}
            merged = []
            for v in vehicles:
                old = by_vin.pop(v["vin"], None)
                if old is None:
                    audit["vehicles_added"] += 1
                    merged.append(v)
                else:
                    merged.append({**v, **{k: val for k, val in old.items() if str(val or "").strip()}})
            # rows the extraction holds that the parser did not find (no VIN printed) are kept
            merged += [v for v in have if not _vin_of(v) or _vin_of(v) in by_vin]
            cov["vehicle_schedule"] = merged

        if drivers:
            have = cov.get("drivers")
            have = have if isinstance(have, list) else []
            keys = {_driver_key(d) for d in have}
            merged = [d if isinstance(d, dict) else {"name": str(d)} for d in have]
            for d in drivers:
                if _driver_key(d) not in keys:
                    merged.append(d)
                    audit["drivers_added"] += 1
            cov["drivers"] = merged
        # a date of birth never travels with the proposal data
        for d in cov.get("drivers") or []:
            if isinstance(d, dict):
                for k in ("date_of_birth", "dob", "birth_date", "birthdate"):
                    d.pop(k, None)

        cov["auto_schedule_audit"] = audit
        if audit["vehicles_added"] or audit["drivers_added"]:
            msg = (f"Auto schedule check ({cov.get('carrier')}): the quote '{audit['source_file']}' lists "
                   f"{audit['quote_vehicles']} vehicles and {audit['quote_drivers']} rated drivers; "
                   f"added {audit['vehicles_added']} vehicles and {audit['drivers_added']} drivers the first read missed.")
            logger.warning(msg)
            notes.append(msg)
            if isinstance(data.get("warnings"), list):
                data["warnings"].append(msg)
    return notes
