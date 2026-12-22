"""The liability quote's own Schedule of Locations decides which hotels it covers.

Why this exists (Downtown Ocala LLC, Dec 21 2026):
The account has two hotels on the property quote (Starr): the Hilton Garden Inn at 120 E Silver
Springs Blvd (Downtown Ocala LLC) and the Holiday Inn Express at 3580 SW 38th Ave (Anchor of
Ocala LLC). The Southlake GL quote covers one of them. Its "Schedule of Locations" page (FUT
1005) lists a single address, 120 E Silver Springs Blvd, and the policy carries CG 21 44,
Designated Premises. The extraction read that address correctly. The proposal still gave the
Holiday Inn Express a Liability tick and printed "Liability Locations: 2", because the builder's
count rules assume a GL quote with three or more rating classes covers every property location.

Those rules exist for quotes whose location list is not in the PDF ("See attached for Schedule
of Locations" with no attachment). When the list IS in the PDF it is the answer, so this module
reads it from the quote's own text and stores it on the coverage:

    cov["premises_schedule"]        [{"number", "address", "city", "state", "zip"}, ...]
    cov["premises_schedule_source"] the file it came from

`proposal_generator` gives a Liability tick only to the locations on that list and counts
Liability Locations from it. Nothing is stored, and the older rules stand, when the quote prints
no such page, when its rows cannot be read cleanly, or when the rating classes point at a
location number the list does not have.

No model call. Layout read: a page headed "Schedule of Locations" whose rows are a location
number followed by "street, city, ST, ZIP" (Futuristic Underwriters / Southlake, form FUT 1005).
"""
import logging
import re

logger = logging.getLogger(__name__)

GL_KEYS = ("general_liability", "general_liability_alt_1", "general_liability_alt_2")

_PAGE_SPLIT_RE = re.compile(r"^--- Page (\d+) ---\s*$", re.M)
_HEADING_RE = re.compile(r"^\s*schedule\s+of\s+locations\s*$", re.I)
# "1   120 E SILVER SPRINGS BLVD, Ocala, FL, 34470"  /  "2  4055 Street Rd, Bensalem, PA 19020"
_ROW_RE = re.compile(
    r"^\s*(?P<num>\d{1,3})\s{2,}(?P<street>\d[^,]{3,80}?),\s*(?P<city>[A-Za-z][A-Za-z .'\-]{1,40}?),\s*"
    r"(?P<state>[A-Z]{2})[,\s]\s*(?P<zip>\d{5})(?:-\d{4})?\s*$")
_FOOTER_RE = re.compile(r"^\s*(?:FUT|GLF|CG|IL)\s?[\dA-Z\- ]{2,12}\s+\d{2}[ /]\d{2}\s*$|^\s*page\s+\d+\s+of\s+\d+\s*$", re.I)
_GL_FILE_RE = re.compile(r"commercial\s+general\s+liability|general\s+liability\s+declarations|"
                         r"coverage\s*[–-]\s*general\s+liability", re.I)


def _pages(text):
    """[(page_number or None, page_text)] from text that carries '--- Page N ---' markers."""
    text = text or ""
    marks = list(_PAGE_SPLIT_RE.finditer(text))
    if not marks:
        return [(None, p) for p in text.split("\f")]
    out = []
    if marks[0].start() > 0:
        out.append((None, text[:marks[0].start()]))
    for i, m in enumerate(marks):
        end = marks[i + 1].start() if i + 1 < len(marks) else len(text)
        out.append((int(m.group(1)), text[m.end():end]))
    return out


def parse_location_schedule(text):
    """Rows of the quote's "Schedule of Locations" page(s), or [] when there is no such page or
    it cannot be read cleanly (a row that is not 'number  street, city, ST, ZIP', numbers that
    do not run 1..N)."""
    rows = []
    for _num, page in _pages(text):
        lines = [ln for ln in page.splitlines() if ln.strip()]
        if not lines or not _HEADING_RE.match(lines[0]):
            continue
        for ln in lines[1:]:
            if _FOOTER_RE.match(ln):
                continue
            m = _ROW_RE.match(ln)
            if not m:
                # a line on the schedule page we do not understand: do not trust the page
                logger.info("GL location schedule: unreadable line on the schedule page, not used: %r", ln.strip()[:90])
                return []
            rows.append({
                "number": str(int(m.group("num"))),
                "address": re.sub(r"\s+", " ", m.group("street")).strip().title(),
                "city": re.sub(r"\s+", " ", m.group("city")).strip().title(),
                "state": m.group("state").upper(),
                "zip": m.group("zip"),
            })
    if not rows:
        return []
    seen, out = set(), []
    for r in rows:                      # the same schedule printed twice (quote and specimen policy)
        key = (r["number"], re.sub(r"[^a-z0-9]", "", r["address"].lower()), r["zip"])
        if key not in seen:
            seen.add(key)
            out.append(r)
    numbers = [int(r["number"]) for r in out]
    if numbers != list(range(1, len(out) + 1)):
        logger.info("GL location schedule: row numbers %s do not run 1..N, not used", numbers)
        return []
    return out


def _class_location_numbers(cov):
    """Location numbers the rating classes point at ('Location #3' -> 3). 'Primary' is 1."""
    nums = set()
    for e in cov.get("schedule_of_classes") or []:
        if not isinstance(e, dict):
            continue
        loc = str(e.get("location") or "").strip().lower()
        if loc in ("primary", "prem 1", "premises 1"):
            nums.add(1)
            continue
        m = re.search(r"(?:loc(?:ation)?|prem(?:ises)?)\s*#?\s*(\d{1,3})\b", loc) or re.fullmatch(r"#?\s*(\d{1,3})", loc)
        if m:
            nums.add(int(m.group(1)))
    return nums


def _pick_gl_text(cov, items):
    """The file this GL coverage came from: it prints a readable location schedule, reads as a
    GL quote and names the coverage's carrier."""
    carrier = re.sub(r"[^a-z ]", "", str(cov.get("carrier", "") or "").lower()).split()
    lead = carrier[0] if carrier else ""
    best, best_score, best_rows = None, 0, []
    for it in items or []:
        text = it.get("text", "") or ""
        if not text or not _GL_FILE_RE.search(text):
            continue
        rows = parse_location_schedule(text)
        if not rows:
            continue
        score = 10
        if lead and (lead in text.lower() or lead in str(it.get("filename", "")).lower()):
            score += 20
        elif lead:
            score -= 15
        if score > best_score:
            best, best_score, best_rows = it, score, rows
    return (best, best_rows) if best_score >= 10 else (None, [])


def schedule_line(row):
    """'120 E Silver Springs Blvd, Ocala, FL 34470' for one schedule row."""
    tail = " ".join(x for x in (row.get("state", ""), row.get("zip", "")) if x)
    return ", ".join(x for x in (row.get("address", ""), row.get("city", ""), tail) if x)


def locations_review_note(data):
    """One review-screen line when the liability quote's own schedule lists fewer hotels than the
    account has: which hotels get no Liability tick. Added once to data["warnings"]; returns it."""
    if not isinstance(data, dict):
        return None
    cov = ((data.get("coverages") or {}).get("general_liability")) or {}
    rows = [r for r in (cov.get("premises_schedule") or []) if isinstance(r, dict) and r.get("address")] \
        if isinstance(cov, dict) else []
    locs = [l for l in (data.get("locations") or []) if isinstance(l, dict) and str(l.get("address") or "").strip()]
    if not rows or not locs:
        return None
    try:
        from proposal_generator import _normalize_addr, _normalize_state, _same_premises
    except Exception:
        return None
    sched = [(_normalize_addr(r.get("address", "")), _normalize_state(r.get("state", ""))) for r in rows]

    def on_schedule(loc):
        a, st = _normalize_addr(loc.get("address", "")), _normalize_state(loc.get("state", ""))
        return any(_same_premises(a, s) and (not st or not sst or st == sst) for s, sst in sched)

    off = [l for l in locs if not on_schedule(l)]
    if not off:
        return None
    carrier = str(cov.get("carrier") or "The liability quote").strip().title()

    def label(l):
        name = str(l.get("name") or l.get("dba") or "").strip()
        addr = ", ".join(x for x in (str(l.get("address") or "").strip(), str(l.get("city") or "").strip()) if x)
        return f"{name} ({addr})" if name else addr

    note = (f"Locations check — liability: the {carrier} quote's own Schedule of Locations lists "
            f"{len(rows)} location{'s' if len(rows) != 1 else ''} ({'; '.join(schedule_line(r) for r in rows)}). "
            f"Not on it, so no Liability tick: {'; '.join(label(l) for l in off)}. "
            f"If the quote should cover {'it' if len(off) == 1 else 'them'}, have the carrier add "
            f"{'the location' if len(off) == 1 else 'the locations'} before binding.")
    ws = data.get("warnings")
    ws = ws if isinstance(ws, list) else ([ws] if ws else [])
    ws = [w for w in ws if not (isinstance(w, str) and w.startswith("Locations check — liability:"))]
    data["warnings"] = ws + [note]
    return note


def run_gl_premises_audit(data, items):
    """Store each GL coverage's own location schedule on it. Returns review notes."""
    notes = []
    covs = (data or {}).get("coverages") or {}
    used_files = set()
    for key in GL_KEYS:
        cov = covs.get(key)
        if not isinstance(cov, dict) or not cov.get("carrier"):
            continue
        src, rows = _pick_gl_text(cov, [it for it in (items or []) if it.get("filename") not in used_files])
        if not src:
            continue
        pointed = _class_location_numbers(cov)
        if pointed and max(pointed) > len(rows):
            logger.info("GL location schedule (%s): rating classes point at location %s but the schedule "
                        "lists %s; not used", key, max(pointed), len(rows))
            continue
        used_files.add(src.get("filename"))
        cov["premises_schedule"] = rows
        cov["premises_schedule_source"] = src.get("filename", "")
        # the section's premises table prints designated_premises: make it the full list
        have = [str(x) for x in (cov.get("designated_premises") or []) if isinstance(x, str) and x.strip()]
        if len(have) < len(rows):
            cov["designated_premises"] = [schedule_line(r) for r in rows]
        logger.info("GL location schedule (%s): %s location(s) from %r: %s", key, len(rows),
                    src.get("filename", ""), "; ".join(schedule_line(r) for r in rows)[:300])
        notes.append({"coverage": key, "locations": len(rows), "source_file": src.get("filename", "")})
    return notes
