"""A liability or auto quote's deductibles reach the proposal whichever model read the quote.

Why this exists (gpt-6.2-sol test, Dec 21 2026):
The proposal prints a coverage's "Deductibles" table from its `deductibles` list. The
extraction prompt's schema named that list for property lines only. gpt-6.1-sol returned it for
general liability and commercial auto anyway; gpt-6.2-sol returns what the schema names and no
more. Same quotes, same premiums, forms and limits on both models, but on gpt-6.2-sol:

  * Kinsale GL: the $5,000 per occurrence and $5K Employee Benefits deductible rows were gone
  * Southlake GL (Downtown Ocala): GL BI/PD $2,500, Liquor $2,500 each common cause, Workplace
    Violence $5,000, Pollution $0 and the 3-day business interruption period were gone
  * Progressive auto: every vehicle's comprehensive and collision deductible was gone (the
    Vehicle Schedule table does not print them)

The prompt now asks for the list on both lines. This module is the net under it: when a GL or
auto coverage still arrives without the list, it is rebuilt from what the extraction does
carry, so the table never depends on a model volunteering a field.

  general liability   gl_deductible + every additional coverage that prints its own deductible
  commercial auto     each vehicle row's comprehensive and collision deductible

Nothing is invented: a row is written only from a value the extraction returned. No model call.

A list the model did return is kept, less one kind of row (Dec 22 2026): asked for every
deductible, gpt-6.2-sol also copied the lines whose "deductible" is the words Not Covered
(Southlake: Contractor's Pollution and Professional Legal Liability, two coverage parts the
quote does not include). That is a coverage part that was not bought, not a deductible, and it
is already shown as Not Covered among the coverage extensions, so those rows are dropped.
"""
import logging
import re

logger = logging.getLogger(__name__)

_ALT_RE = re.compile(r"^(general_liability|commercial_auto)(?:_alt_\d+)?$")
_NONE_VALUES = {"", "none", "n/a", "na", "nil", "not applicable", "not shown", "not stated", "not provided",
                "null", "-", "--", "—", "tbd", "included", "see policy"}
_ZERO_RE = re.compile(r"^\$?\s*0(?:\.0+)?\s*$")
_NOT_COVERED_RE = re.compile(r"^(?:not\s+covered|not\s+included|excluded|no\s+coverage|not\s+applicable|n/?a)\.?$", re.I)
_VEHICLE_FIELDS = (("comprehensive_deductible", "Comprehensive"), ("collision_deductible", "Collision"))
_AC_DEDUCTIBLE_FIELDS = ("deductible", "retention", "waiting_period", "deductible_period")


def _text(v):
    if v is None or isinstance(v, (dict, list, bool)):
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def _printed(v):
    """The value as printed, or '' when it says nothing ('', 'None', 'N/A')."""
    t = _text(v)
    return "" if t.lower().rstrip(".") in _NONE_VALUES else t


def _has_rows(cov):
    rows = cov.get("deductibles")
    return isinstance(rows, list) and any(
        (isinstance(r, dict) and (_text(r.get("description")) or _text(r.get("amount")))) or (isinstance(r, str) and r.strip())
        for r in rows)


def _gl_rows(cov):
    rows = []
    main = _printed(cov.get("gl_deductible"))
    if main and not _ZERO_RE.match(main):
        rows.append({"description": "General Liability", "amount": main})
    extra = 0
    for ac in cov.get("additional_coverages") or []:
        if not isinstance(ac, dict):
            continue
        name = _text(ac.get("description") or ac.get("coverage") or ac.get("name"))
        if not name:
            continue
        for f in _AC_DEDUCTIBLE_FIELDS:
            val = _printed(ac.get(f))
            if val:
                rows.append({"description": name, "amount": val})
                extra += 1
                break
    # the GL deductible alone already prints on the section's Deductible line
    return rows if extra else []


def _vehicle_label(v, i):
    num = _text(v.get("number") or v.get("vehicle_number") or v.get("veh") or "")
    num = num if re.fullmatch(r"\d{1,3}", num) else str(i)
    desc = " ".join(x for x in (_text(v.get("year")), _text(v.get("make")), _text(v.get("model"))) if x)
    return f"Vehicle {num}" + (f" ({desc})" if desc else "")


def _auto_rows(cov):
    rows = []
    vehicles = cov.get("vehicle_schedule") or cov.get("vehicles") or []
    for i, v in enumerate(vehicles if isinstance(vehicles, list) else [], 1):
        if not isinstance(v, dict):
            continue
        label = _vehicle_label(v, i)
        for field, name in _VEHICLE_FIELDS:
            val = _printed(v.get(field))
            if val:
                rows.append({"description": f"{label} - {name}", "amount": val})
    return rows


def _drop_not_covered(key, cov):
    """Take out of a returned list the rows whose amount is only the words Not Covered."""
    rows = cov.get("deductibles")
    if not isinstance(rows, list):
        return 0
    kept = [r for r in rows
            if not (isinstance(r, dict) and _NOT_COVERED_RE.match(_text(r.get("amount"))))]
    dropped = len(rows) - len(kept)
    if dropped:
        cov["deductibles"] = kept
        logger.info("Deductibles (%s): %s row(s) that only said Not Covered left off the table", key, dropped)
    return dropped


def fill_missing_deductibles(data):
    """Rebuild a missing `deductibles` list on GL and auto coverages. Returns [(key, rows added)]."""
    done = []
    covs = (data or {}).get("coverages") if isinstance(data, dict) else None
    if not isinstance(covs, dict):
        return done
    for key, cov in covs.items():
        m = _ALT_RE.match(str(key))
        if not m or not isinstance(cov, dict):
            continue
        _drop_not_covered(key, cov)
        if _has_rows(cov):
            continue
        rows = _gl_rows(cov) if m.group(1) == "general_liability" else _auto_rows(cov)
        if rows:
            cov["deductibles"] = rows
            cov["deductibles_source"] = ("gl_deductible and additional coverages" if m.group(1) == "general_liability"
                                         else "vehicle schedule")
            logger.info("Deductibles (%s): list was not returned; %s row(s) rebuilt from the %s",
                        key, len(rows), cov["deductibles_source"])
            done.append((key, len(rows)))
    return done
