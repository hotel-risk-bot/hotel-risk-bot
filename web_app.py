"""
Hotel Insurance Proposal - Web Application
Flask-based web interface for uploading quote PDFs/SOVs, reviewing extracted data,
editing fields, and generating branded DOCX proposals.

Runs alongside the existing Telegram bot on a separate port.
"""

import os
import json
import logging
import tempfile
import uuid
import threading
from pathlib import Path
from datetime import datetime

from flask import Flask, request, jsonify, send_file, render_template

from proposal_extractor import ProposalExtractor, extract_text_from_pdf_smart, extract_text_from_excel
from proposal_generator import generate_proposal, _sanitize_for_render
from extraction_validator import validate_extraction
from sov_parser import parse_sov, is_sov_file, aggregate_locations

logging.basicConfig(level=logging.INFO)
import log_redact  # noqa: E402
log_redact.install()  # keeps API keys and the Telegram bot token out of the logs
logger = logging.getLogger(__name__)

# ─── Launch Telegram bot as a subprocess alongside the web app ───
_bot_process = None

def _start_bot_subprocess():
    """Start bot.py as a subprocess if not already running.
    This ensures the Telegram bot runs alongside gunicorn."""
    global _bot_process
    import subprocess
    import sys
    if _bot_process is not None and _bot_process.poll() is None:
        logger.info("Bot subprocess already running (pid=%s)", _bot_process.pid)
        return
    bot_script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "bot.py")
    if not os.path.exists(bot_script):
        logger.warning("bot.py not found at %s - Telegram bot will not start", bot_script)
        return
    logger.info("Starting Telegram bot subprocess: %s", bot_script)
    _bot_process = subprocess.Popen(
        [sys.executable, bot_script],
        stdout=None,
        stderr=None,
        env=os.environ.copy(),
    )
    logger.info("Telegram bot subprocess started (pid=%s)", _bot_process.pid)

# Auto-start the bot when this module is loaded by gunicorn
# Use a file-based lock to ensure only one worker starts the bot
_BOT_LOCK_FILE = os.path.join(tempfile.gettempdir(), "hotel_risk_bot.lock")

# Clean up stale lock file from previous deployments
try:
    os.unlink(_BOT_LOCK_FILE)
except FileNotFoundError:
    pass

def _should_start_bot():
    """Check if this is the first worker to start (use file lock)."""
    try:
        fd = os.open(_BOT_LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, str(os.getpid()).encode())
        os.close(fd)
        return True
    except FileExistsError:
        # Another worker already started the bot
        return False

if os.environ.get("TELEGRAM_TOKEN") or os.environ.get("TELEGRAM_BOT_TOKEN"):
    if _should_start_bot():
        _start_bot_subprocess()
    else:
        logger.info("Bot subprocess already started by another worker - skipping")
else:
    logger.warning("No TELEGRAM_TOKEN or TELEGRAM_BOT_TOKEN found - Telegram bot will not start")

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max upload

# File-backed session storage to survive across workers/restarts
# Use a STABLE directory path so sessions survive Railway redeploys within the same container
_default_upload_dir = os.path.join(tempfile.gettempdir(), "proposal_web_uploads")
UPLOAD_DIR = os.environ.get("UPLOAD_DIR", _default_upload_dir)
os.makedirs(UPLOAD_DIR, exist_ok=True)
SESSION_FILE = os.path.join(UPLOAD_DIR, "_sessions.json")
logger.info(f"Upload directory: {UPLOAD_DIR}")


def _load_sessions():
    """Load sessions from disk."""
    try:
        if os.path.exists(SESSION_FILE):
            with open(SESSION_FILE, 'r') as f:
                return json.load(f)
    except Exception as e:
        logger.warning(f"Failed to load sessions: {e}")
    return {}


def _save_sessions(sessions):
    """Save sessions to disk."""
    try:
        with open(SESSION_FILE, 'w') as f:
            json.dump(sessions, f)
    except Exception as e:
        logger.warning(f"Failed to save sessions: {e}")


def _get_session(session_id):
    """Get a session by ID."""
    sessions = _load_sessions()
    return sessions.get(session_id)


def _set_session(session_id, data):
    """Set a session by ID."""
    sessions = _load_sessions()
    sessions[session_id] = data
    _save_sessions(sessions)


# ─── Helper functions (ported from proposal_handler.py) ───

def _normalize_coverages(data):
    """Ensure coverages is always a dict with dict values, not a list."""
    if data is None:
        return data
    covs = data.get("coverages", {})
    if isinstance(covs, list):
        normalized = {}
        for item in covs:
            if isinstance(item, dict):
                cov_type = item.get("coverage_type", item.get("type", "unknown"))
                if cov_type not in normalized:
                    normalized[cov_type] = item
                else:
                    # Competing quote — find next available alt slot
                    for alt_n in range(1, 5):
                        alt_key = f"{cov_type}_alt_{alt_n}"
                        if alt_key not in normalized:
                            normalized[alt_key] = item
                            break
            elif isinstance(item, str):
                normalized[item] = {}
        data["coverages"] = normalized
    elif not isinstance(covs, dict):
        data["coverages"] = {}

    covs = data.get("coverages", {})
    if isinstance(covs, dict):
        for key, val in list(covs.items()):
            if isinstance(val, list):
                if len(val) == 1 and isinstance(val[0], dict):
                    covs[key] = val[0]
                elif len(val) > 1:
                    for item in val:
                        if isinstance(item, dict):
                            covs[key] = item
                            break
                    else:
                        covs[key] = {}
                else:
                    covs[key] = {}
            elif not isinstance(val, dict):
                covs[key] = {}

    return data


def _merge_extraction_results(existing, new_data):
    """Merge extraction results from multiple PDFs into a single data structure."""
    if not existing:
        return _normalize_coverages(new_data)
    if not new_data or "error" in new_data:
        return existing

    _normalize_coverages(existing)
    _normalize_coverages(new_data)

    merged = json.loads(json.dumps(existing))

    # Merge client_info
    existing_ci = merged.get("client_info", {})
    new_ci = new_data.get("client_info", {})
    for key, val in new_ci.items():
        if val and val != "N/A" and (not existing_ci.get(key) or existing_ci.get(key) == "N/A"):
            existing_ci[key] = val
    merged["client_info"] = existing_ci

    # Merge coverages with auto-promotion and standalone prioritization
    existing_covs = merged.get("coverages", {})
    new_covs = new_data.get("coverages", {})

    def _cov_premium(cov):
        """Extract numeric premium from a coverage dict."""
        if not isinstance(cov, dict):
            return 0
        p = cov.get("total_premium") or cov.get("premium") or 0
        try:
            return float(str(p).replace(",", "").replace("$", ""))
        except (ValueError, TypeError):
            return 0

    def _is_standalone(cov):
        """Check if a coverage appears to be a standalone policy (has its own carrier and premium)."""
        if not isinstance(cov, dict):
            return False
        has_carrier = bool(cov.get("carrier", "").strip())
        has_premium = _cov_premium(cov) > 0
        has_limits = bool(cov.get("limits"))
        return has_carrier and (has_premium or has_limits)

    for cov_key, cov_data in new_covs.items():
        if cov_key not in existing_covs:
            existing_covs[cov_key] = cov_data
        elif cov_key == "umbrella":
            if "umbrella_layer_2" not in existing_covs:
                existing_covs["umbrella_layer_2"] = cov_data
            elif "umbrella_layer_3" not in existing_covs:
                existing_covs["umbrella_layer_3"] = cov_data
        elif cov_key == "property":
            if "excess_property" not in existing_covs:
                existing_covs["excess_property"] = cov_data
            elif "excess_property_2" not in existing_covs:
                existing_covs["excess_property_2"] = cov_data
        else:
            # For other coverages (cyber, epli, crime, etc.): prioritize standalone
            # policy over bundled/incidental coverage from another quote
            existing_cov = existing_covs[cov_key]
            new_is_standalone = _is_standalone(cov_data)
            existing_is_standalone = _is_standalone(existing_cov)
            new_premium = _cov_premium(cov_data)
            existing_premium = _cov_premium(existing_cov)
            # Replace if: new is standalone and existing isn't, or new has higher premium
            if (new_is_standalone and not existing_is_standalone) or \
               (new_is_standalone and existing_is_standalone and new_premium > existing_premium):
                logger.info(f"Replacing {cov_key} coverage: {existing_cov.get('carrier', 'unknown')} "
                           f"(${existing_premium:,.0f}) -> {cov_data.get('carrier', 'unknown')} "
                           f"(${new_premium:,.0f})")
                existing_covs[cov_key] = cov_data
    merged["coverages"] = existing_covs

    # Post-merge validation: detect excess LIABILITY misclassified as excess PROPERTY
    # If excess_property has underlying_insurance referencing umbrella/GL, it's actually an umbrella layer
    for ep_key in ["excess_property", "excess_property_2"]:
        ep_data = existing_covs.get(ep_key)
        if not isinstance(ep_data, dict):
            continue
        # Check indicators that this is actually an excess liability, not excess property
        is_liability = False
        # Check 1: underlying_insurance references umbrella or GL
        underlying = ep_data.get("underlying_insurance", [])
        for u in (underlying if isinstance(underlying, list) else []):
            u_cov = str(u.get("coverage", "")).lower() if isinstance(u, dict) else ""
            if any(kw in u_cov for kw in ["umbrella", "general liability", "gl", "excess"]):
                is_liability = True
                break
        # Check 2: tower_structure mentions "xs primary" or "excess of" umbrella
        tower = ep_data.get("tower_structure", [])
        for t in (tower if isinstance(tower, list) else []):
            t_limits = str(t.get("limits", "")).lower() if isinstance(t, dict) else ""
            if "xs" in t_limits and "primary" in t_limits:
                is_liability = True
                break
        # Check 3: carrier name or coverage description contains "excess liability"
        carrier_str = str(ep_data.get("carrier", "")).lower()
        # Check if there are no property-specific fields (no TIV, no building values, no coinsurance)
        has_property_fields = bool(ep_data.get("tiv") or ep_data.get("coinsurance") or ep_data.get("valuation"))
        if not has_property_fields and not is_liability:
            # Additional check: look at the forms/endorsements for liability indicators
            forms = ep_data.get("forms_endorsements", [])
            for f in (forms if isinstance(forms, list) else []):
                f_desc = str(f.get("description", f) if isinstance(f, dict) else f).lower()
                if "liability" in f_desc or "umbrella" in f_desc:
                    is_liability = True
                    break
        if is_liability:
            # Move to the next available umbrella slot
            moved = False
            for umb_slot in ["umbrella", "umbrella_layer_2", "umbrella_layer_3"]:
                if umb_slot not in existing_covs:
                    existing_covs[umb_slot] = existing_covs.pop(ep_key)
                    logger.info(f"Post-merge fix: moved {ep_key} ({ep_data.get('carrier', 'unknown')}) -> {umb_slot} (was misclassified as excess property)")
                    moved = True
                    break
            if not moved:
                logger.warning(f"Post-merge: {ep_key} appears to be excess liability but all umbrella slots are full")

    # Merge locations
    existing_locs = merged.get("locations", [])
    existing_addrs = {loc.get("address", "").upper() for loc in existing_locs}
    for loc in new_data.get("locations", []):
        addr = loc.get("address", "").upper()
        if addr and addr not in existing_addrs:
            existing_locs.append(loc)
            existing_addrs.add(addr)
    merged["locations"] = existing_locs

    # Merge named insureds (with fuzzy deduplication)
    existing_named = merged.get("named_insureds", [])
    if not isinstance(existing_named, list):
        existing_named = [existing_named] if existing_named else []
    def _ni_name(ni):
        if isinstance(ni, dict):
            return ni.get("name", "").strip()
        return str(ni).strip()
    existing_name_strings = [_ni_name(ni) for ni in existing_named]
    for ni in new_data.get("named_insureds", []):
        name_key = _ni_name(ni)
        if name_key and not _is_duplicate_named_insured(name_key, existing_name_strings):
            existing_named.append(ni)
            existing_name_strings.append(name_key)
    merged["named_insureds"] = existing_named

    # Merge additional_named_insureds from carrier quote into named_insureds
    # These come from the "Additional Named Insureds Schedule" on the carrier quote
    # and are the PRIMARY source for named insured data
    additional_named = new_data.get("additional_named_insureds", [])
    if not additional_named:
        additional_named = merged.get("additional_named_insureds", [])
    if additional_named:
        logger.info(f"Merging {len(additional_named)} additional_named_insureds from carrier quote")
        for ani in additional_named:
            ani_name = _ni_name(ani)
            if ani_name and not _is_duplicate_named_insured(ani_name, existing_name_strings):
                # Mark as from carrier quote (primary source)
                if isinstance(ani, dict):
                    ani["relationship"] = ani.get("relationship", "Additional Named Insured")
                existing_named.append(ani)
                existing_name_strings.append(ani_name)
                logger.info(f"  Added additional named insured from carrier quote: {ani_name}")
        merged["named_insureds"] = existing_named
        # Also preserve the raw list for reference
        merged["additional_named_insureds"] = additional_named

    # Merge additional interests
    existing_ai = merged.get("additional_interests", [])
    existing_ai_names = {ai.get("name_address", "") for ai in existing_ai}
    for ai in new_data.get("additional_interests", []):
        if ai.get("name_address", "") not in existing_ai_names:
            existing_ai.append(ai)
    merged["additional_interests"] = existing_ai

    # Merge expiring premiums
    existing_exp = merged.get("expiring_premiums", {})
    new_exp = new_data.get("expiring_premiums", {})
    for key, val in new_exp.items():
        if val and val != 0 and (not existing_exp.get(key) or existing_exp.get(key) == 0):
            existing_exp[key] = val
    merged["expiring_premiums"] = existing_exp

    # Merge payment options
    existing_pay = merged.get("payment_options", [])
    for po in new_data.get("payment_options", []):
        existing_pay.append(po)
    merged["payment_options"] = existing_pay

    return merged


def _normalize_entity_name(name):
    """Normalize entity name for deduplication.
    Strips punctuation, normalizes whitespace, lowercases.
    'OM Belleville, LLC' and 'OM Belleville LLC' -> 'om belleville llc'
    'Westhampton Hospitality LLC' and 'Westampton Hospitality LLC' -> handled by fuzzy match
    """
    if not name:
        return ""
    import re
    n = name.strip().lower()
    # Remove all punctuation except spaces
    n = re.sub(r'[^a-z0-9\s]', '', n)
    # Normalize whitespace
    n = re.sub(r'\s+', ' ', n).strip()
    return n


def _entity_names_match(name1, name2):
    """Check if two entity names match, allowing for minor spelling differences."""
    n1 = _normalize_entity_name(name1)
    n2 = _normalize_entity_name(name2)
    if not n1 or not n2:
        return False
    # Exact match after normalization
    if n1 == n2:
        return True
    # Check if one contains the other (for partial matches like 'OM Belleville' vs 'OM Belleville LLC')
    if n1 in n2 or n2 in n1:
        return True
    # Fuzzy match: allow 1-2 character differences (handles Westhampton vs Westampton)
    if abs(len(n1) - len(n2)) <= 2:
        # Simple edit distance check - count differing characters
        shorter, longer = (n1, n2) if len(n1) <= len(n2) else (n2, n1)
        if len(longer) > 5:  # Only for names long enough
            # Check character-by-character with shift tolerance
            diffs = 0
            j = 0
            for i in range(len(shorter)):
                if j < len(longer) and shorter[i] == longer[j]:
                    j += 1
                else:
                    diffs += 1
                    # Try skipping a character in the longer string
                    if j + 1 < len(longer) and shorter[i] == longer[j + 1]:
                        j += 2
                    else:
                        j += 1
            diffs += len(longer) - j
            if diffs <= 2:
                return True
    return False


def _is_duplicate_named_insured(new_name, existing_names_list):
    """Check if a named insured already exists in the list (fuzzy match)."""
    for existing in existing_names_list:
        if _entity_names_match(new_name, existing):
            return True
    return False


def _is_hospitality_sov(sv):
    """HUB Hospitality SOV (pipeline export): "<Client> Hospitality SOV.xlsx" with Client Name /
    Corporate Name (LLC) / DBA / sales columns. Carrier and wholesaler property SOVs (Amwins,
    AmRisc, Starr) carry building values but no Client Name column."""
    fn = str(sv.get("_source_filename") or "").lower()
    locs = [l for l in (sv.get("locations", []) or []) if isinstance(l, dict)]
    hits = sum(1 for l in locs if str(l.get("client_name") or "").strip())
    if locs and hits >= max(1, (len(locs) + 1) // 2):
        return True
    wholesaler = any(w in fn for w in ("amwins", "amrisc", "starr", "crc", "rt specialty", "rtspecialty",
                                       "burns", "ryan", "hotelbound", "carrier"))
    return ("hospitality sov" in fn or "hospitality_sov" in fn) and not wholesaler


def _select_sov_roles(all_sov_results):
    """Pick (location_master, property_sov) from every SOV parsed for this session (Oct 12 2026).

    Before: an SOV with TIV over $10K was "the property SOV" and one without TIV "the pipeline
    SOV". The HUB Hospitality SOV carries TIV for the property-covered hotels and $0 for the
    liability-only ones, so uploaded next to an Amwins property SOV both looked like property
    SOVs; the tie went to the first upload and the Hospitality SOV - three hotels with corporate
    names and DBAs - was dropped (Jasmin Hospitality: Courtyard Orlando plus the Fairfield Inns
    in West Palm Beach and Vero Beach).

    Stefan's rule (Oct 12 2026): the property quote uses the property SOV (Amwins, strictly
    property); everything else for liability - locations, corporate names, DBAs, named
    insureds - comes from the Hospitality SOV.
      * location master = the Hospitality-format SOV (most locations if several); without one,
        the SOV listing the most locations (ties: more corporate names, then not the TIV SOV);
      * property SOV = the highest-TIV SOV other than the master, else the master itself.
    The two are merged by address in _merge_sov_data (TIVs and building values from the
    property SOV); the generator's property Schedule of Values reads the property SOV."""
    if not all_sov_results:
        return None, None

    def _tiv(sv):
        return (sv.get("totals", {}) or {}).get("tiv", 0) or 0

    def _nlocs(sv):
        return len(sv.get("locations", []) or [])

    def _corp(sv):
        return sum(1 for l in (sv.get("locations", []) or [])
                   if isinstance(l, dict) and str(l.get("corporate_name") or "").strip())

    hosp = [sv for sv in all_sov_results if _is_hospitality_sov(sv)]
    if hosp:
        master = max(hosp, key=lambda sv: (_nlocs(sv), _corp(sv)))
    else:
        top_tiv = None
        for sv in all_sov_results:
            if _tiv(sv) > 10000 and (top_tiv is None or _tiv(sv) > _tiv(top_tiv)):
                top_tiv = sv
        master = max(all_sov_results,
                     key=lambda sv: (_nlocs(sv), _corp(sv), 0 if sv is top_tiv else 1))
    property_sov = None
    for sv in all_sov_results:
        if sv is master or _tiv(sv) <= 10000:
            continue
        if property_sov is None or _tiv(sv) > _tiv(property_sov):
            property_sov = sv
    if property_sov is None and _tiv(master) > 10000:
        property_sov = master
    return master, property_sov


def _merge_sov_data(pipeline_sov, property_sov):
    """Merge pipeline SOV (complete location list, corporate names) with property SOV (TIV values).

    Pipeline SOV = Hospitality SOV with all locations, corporate names, class codes, policies column.
    Property SOV = AmRisc/GHM SOV with real building/contents/BI/TIV dollar values.

    Strategy: Start with pipeline SOV locations, cross-reference property SOV by address to fill TIVs.
    """
    import re
    logger.info(f"_merge_sov_data: pipeline={len(pipeline_sov.get('locations', []))} locs, "
                f"property={len(property_sov.get('locations', []))} locs")

    def _norm_addr(addr):
        """Normalize address for fuzzy matching."""
        a = re.sub(r'[,.]', ' ', str(addr).strip().lower())
        a = re.sub(r'\b(road|rd|street|st|avenue|ave|drive|dr|boulevard|blvd|highway|hwy|lane|ln|pike|pk|plaza|plz|court|ct|interstate|ih)\b', '', a)
        a = re.sub(r'\b(united states|usa|us)\b', '', a)
        # Strip all state names (full names get in the way of address matching)
        a = re.sub(r'\b(alabama|alaska|arizona|arkansas|california|colorado|connecticut|delaware|florida|georgia|hawaii|idaho|illinois|indiana|iowa|kansas|kentucky|louisiana|maine|maryland|massachusetts|michigan|minnesota|mississippi|missouri|montana|nebraska|nevada|new hampshire|new jersey|new mexico|new york|north carolina|north dakota|ohio|oklahoma|oregon|pennsylvania|rhode island|south carolina|south dakota|tennessee|texas|utah|vermont|virginia|washington|west virginia|wisconsin|wyoming)\b', '', a)
        a = re.sub(r'[^a-z0-9]', '', a)
        return a

    def _extract_house_number(addr_norm):
        m = re.match(r'(\d+)', addr_norm)
        return m.group(1) if m else None

    def _get_street_words(addr_norm):
        return [w for w in re.findall(r'[a-z]+', addr_norm) if len(w) > 2]

    # Build property SOV address lookup, aggregating multiple buildings at same address
    prop_addr_lookup = {}
    for loc in property_sov.get("locations", []):
        addr = (loc.get("address", "") or "").strip()
        if not addr:
            continue
        addr_norm = _norm_addr(addr)
        if addr_norm in prop_addr_lookup:
            existing = prop_addr_lookup[addr_norm]
            for vf in ("building_value", "contents_value", "bi_value", "other_value",
                        "pool_value", "sign_value", "tiv", "num_rooms", "square_footage"):
                existing[vf] = (existing.get(vf, 0) or 0) + (loc.get(vf, 0) or 0)
        else:
            prop_addr_lookup[addr_norm] = dict(loc)

    # Match pipeline locations to property SOV by address
    result = dict(pipeline_sov)
    result["locations"] = []
    result["_property_sov"] = property_sov
    _matched_prop_keys = set()

    for p_loc in pipeline_sov.get("locations", []):
        merged_loc = dict(p_loc)
        p_addr = (p_loc.get("address", "") or "").strip()
        p_addr_norm = _norm_addr(p_addr)
        p_house = _extract_house_number(p_addr_norm)
        p_street_words = _get_street_words(p_addr_norm)
        p_city = (p_loc.get("city", "") or "").strip().lower()
        p_city_norm = re.sub(r'[^a-z]', '', p_city)

        best_match = None
        # Try exact normalized address match first
        if p_addr_norm and p_addr_norm in prop_addr_lookup:
            best_match = (p_addr_norm, prop_addr_lookup[p_addr_norm])
        else:
            # Fuzzy match: same house number + at least one common street word
            for prop_addr_norm, prop_loc in prop_addr_lookup.items():
                prop_house = _extract_house_number(prop_addr_norm)
                if p_house and prop_house and p_house == prop_house:
                    prop_street_words = _get_street_words(prop_addr_norm)
                    common = set(p_street_words) & set(prop_street_words)
                    if common:
                        best_match = (prop_addr_norm, prop_loc)
                        break
                    # Fallback: house number match + same city
                    prop_city = (prop_loc.get("city", "") or "").strip().lower()
                    prop_city_norm = re.sub(r'[^a-z]', '', prop_city)
                    if p_city_norm and prop_city_norm and p_city_norm == prop_city_norm:
                        best_match = (prop_addr_norm, prop_loc)
                        break

        if best_match:
            _matched_prop_keys.add(best_match[0])
            _, prop_loc = best_match
            for vf in ("building_value", "contents_value", "bi_value", "other_value",
                        "pool_value", "sign_value", "tiv", "num_rooms", "square_footage",
                        "construction_type", "year_built", "num_stories", "roof_type"):
                if prop_loc.get(vf) is not None:
                    merged_loc[vf] = prop_loc[vf]
            # Extract corporate name from property SOV "Corp LLC dba Brand" format
            prop_dba = (prop_loc.get("dba", "") or prop_loc.get("hotel_flag", "") or "").strip()
            if not merged_loc.get("corporate_name") and prop_dba:
                if " dba " in prop_dba.lower():
                    parts = re.split(r'\s+dba\s+', prop_dba, flags=re.IGNORECASE)
                    if len(parts) == 2:
                        merged_loc["corporate_name"] = parts[0].strip()
                        if not merged_loc.get("dba"):
                            merged_loc["dba"] = parts[1].strip()
                else:
                    if not merged_loc.get("corporate_name"):
                        merged_loc["corporate_name"] = prop_dba
            logger.info(f"  Matched: {p_addr} -> TIV={merged_loc.get('tiv', 0):,}")
        else:
            logger.info(f"  No property match: {p_addr} (TIV will be $0)")

        result["locations"].append(merged_loc)

    # Union (Oct 12 2026): a property-SOV location that matched no location on the master
    # SOV is still a covered hotel - keep it instead of silently dropping it.
    result["_tiv_only_added"] = []
    for prop_addr_norm, prop_loc in prop_addr_lookup.items():
        if prop_addr_norm in _matched_prop_keys or (prop_loc.get("tiv", 0) or 0) <= 0:
            continue
        _extra = dict(prop_loc)
        _extra["_from_tiv_sov"] = True
        result["locations"].append(_extra)
        _lbl = ", ".join(x for x in (str(prop_loc.get("address", "") or "").strip(),
                                     str(prop_loc.get("city", "") or "").strip()) if x)
        result["_tiv_only_added"].append(_lbl or "unnamed location")
        logger.info(f"  Property SOV location not on the location SOV, added: {_lbl} "
                    f"(TIV={prop_loc.get('tiv', 0):,})")

    # Filter out erroneous TIV values (e.g., $1 placeholders) — no hotel has TIV < $1,000
    MIN_TIV_THRESHOLD = 1000
    for loc in result["locations"]:
        loc_tiv = loc.get("tiv", 0) or 0
        if 0 < loc_tiv < MIN_TIV_THRESHOLD:
            logger.info(f"  Filtering erroneous TIV ${loc_tiv:,.0f} for {loc.get('address', 'unknown')} (below ${MIN_TIV_THRESHOLD:,} threshold)")
            loc["tiv"] = 0

    # Recalculate totals
    total_tiv = sum((loc.get("tiv", 0) or 0) for loc in result["locations"])
    total_bldg = sum((loc.get("building_value", 0) or 0) for loc in result["locations"])
    total_cont = sum((loc.get("contents_value", 0) or 0) for loc in result["locations"])
    total_bi = sum((loc.get("bi_value", 0) or 0) for loc in result["locations"])
    result["totals"] = {"tiv": total_tiv, "building": total_bldg, "contents": total_cont, "bi": total_bi}

    logger.info(f"_merge_sov_data result: {len(result['locations'])} locations, TIV=${total_tiv:,.0f}")
    return result



_STREET_SUFFIX = {"road": "rd", "street": "st", "avenue": "ave", "drive": "dr", "boulevard": "blvd",
                  "highway": "hwy", "lane": "ln", "parkway": "pkwy", "court": "ct", "place": "pl",
                  "circle": "cir", "plaza": "plz", "terrace": "ter", "trail": "trl", "pike": "pk",
                  "north": "n", "south": "s", "east": "e", "west": "w"}


def _street_tokens(addr):
    """Tokens of the street part of an address (text before the first comma)."""
    import re as _re
    first = str(addr or "").split(",")[0].lower()
    return [_STREET_SUFFIX.get(t, t) for t in _re.findall(r"[a-z0-9]+", first)]


def _same_street_address(a, b):
    """Same building: identical street tokens, or same house number + a shared street word."""
    ta, tb = _street_tokens(a), _street_tokens(b)
    if not ta or not tb:
        return False
    if ta == tb:
        return True
    if not (ta[0].isdigit() and tb[0].isdigit() and ta[0] == tb[0]):
        return False
    generic = set(_STREET_SUFFIX.values())
    wa = {t for t in ta[1:] if len(t) > 2 and not t.isdigit() and t not in generic}
    wb = {t for t in tb[1:] if len(t) > 2 and not t.isdigit() and t not in generic}
    return bool(wa & wb)


def _schedule_addresses(extracted_data):
    """Every premises address a coverage schedule names (GL designated premises / class schedule,
    property schedule of values / coverage by location)."""
    out = []
    covs = extracted_data.get("coverages", {}) if isinstance(extracted_data, dict) else {}
    for cov in (covs.values() if isinstance(covs, dict) else []):
        if not isinstance(cov, dict):
            continue
        for dp in cov.get("designated_premises") or []:
            if isinstance(dp, str):
                out.append(dp)
            elif isinstance(dp, dict):
                out.append(str(dp.get("address") or dp.get("location") or ""))
        for key in ("schedule_of_classes", "coverage_by_location", "schedule_of_values", "locations"):
            rows = cov.get(key) or []
            if not isinstance(rows, list):
                continue
            for row in rows:
                if isinstance(row, str):
                    out.append(row)
                elif isinstance(row, dict):
                    out.append(str(row.get("address") or row.get("location") or ""))
    return [a for a in out if a and any(ch.isdigit() for ch in a)]


def _quote_only_locations(extracted_data, sov_locations):
    """Locations the quotes list that no SOV has (Oct 12 2026).

    _enrich_with_sov replaces the extracted locations with the SOV's. When the SOV covers only
    the property hotels (an Amwins property SOV) the liability-only hotels on the GL schedule
    used to vanish from the review screen. A quote location is kept when a coverage schedule
    (GL designated premises / class schedule, property schedule) names the same address, so a
    mailing or management-office address the model picked up is never added."""
    gpt_locs = extracted_data.get("locations", []) or []
    sched = _schedule_addresses(extracted_data)
    placeholders = {"hotel/motel", "hotel", "motel", "hotel or motel", "pending", "insured property"}
    kept = []
    for gl in gpt_locs:
        if not isinstance(gl, dict):
            continue
        addr = str(gl.get("address") or "").strip()
        if not addr or not _street_tokens(addr) or not _street_tokens(addr)[0].isdigit():
            continue
        if any(_same_street_address(addr, sl.get("address", "")) for sl in sov_locations):
            continue
        if any(_same_street_address(addr, k.get("address", "")) for k in kept):
            continue
        if not any(_same_street_address(addr, sa) for sa in sched):
            continue
        name = str(gl.get("name") or "").strip()
        if name.lower() in placeholders:
            name = ""
        name = (name or str(gl.get("dba") or "").strip()
                or str(gl.get("corporate_entity") or "").strip() or "Pending")
        try:
            tiv = float(str(gl.get("tiv") or 0).replace("$", "").replace(",", "") or 0)
        except ValueError:
            tiv = 0
        kept.append({
            "name": name,
            "address": addr,
            "city": str(gl.get("city") or "").strip(),
            "state": str(gl.get("state") or "").strip(),
            "zip": str(gl.get("zip") or "").strip(),
            "rooms": 0,
            "tiv": tiv,
            "source": "quote",
        })
    return kept


def _enrich_with_sov(extracted_data, sov_data):
    """Enrich extracted data with SOV information (DBA, locations, etc.)."""
    logger.info(f"_enrich_with_sov called. sov_data type={type(sov_data).__name__}, "
                f"has_error={'error' in sov_data if sov_data else 'N/A'}, "
                f"num_locations={len(sov_data.get('locations', [])) if sov_data else 0}")
    if not sov_data or "error" in sov_data:
        logger.warning(f"_enrich_with_sov: skipping - sov_data is {'empty/None' if not sov_data else 'has error: ' + str(sov_data.get('error'))}")
        return

    # Store SOV data
    extracted_data["sov_data"] = sov_data

    # Populate locations from SOV
    sov_locations = []
    for loc in sov_data.get("locations", []):
        loc_entry = {
            "name": loc.get("dba") or loc.get("hotel_flag") or loc.get("corporate_name", ""),
            "address": loc.get("address", ""),
            "city": loc.get("city", ""),
            "state": loc.get("state", ""),
            "zip": loc.get("zip_code", ""),
            "rooms": loc.get("num_rooms", 0),
            "tiv": loc.get("tiv", 0),
            "building_value": loc.get("building_value", 0),
            "contents_value": loc.get("contents_value", 0),
            "bi_value": loc.get("bi_value", 0),
            "construction": loc.get("construction_type", ""),
            "year_built": loc.get("year_built", 0),
            "stories": loc.get("stories", 0),
            "sprinkler": loc.get("sprinkler_pct", ""),
            "roof_type": loc.get("roof_type", ""),
            "roof_year": loc.get("roof_year", 0),
            "flood_zone": loc.get("flood_zone", ""),
            "aop_deductible": loc.get("aop_deductible", 0),
        }
        sov_locations.append(loc_entry)

    # REPLACE GPT-extracted locations with SOV locations (SOV is authoritative for property data)
    logger.info(f"_enrich_with_sov: replacing {len(extracted_data.get('locations', []))} GPT locations "
                f"with {len(sov_locations)} SOV locations")
    for i, sl in enumerate(sov_locations[:3]):
        logger.info(f"  SOV loc {i+1}: name='{sl.get('name', '')}', tiv={sl.get('tiv', 0)}, addr='{sl.get('address', '')}'")
    # ...but keep quote-scheduled hotels the SOV does not list (see _quote_only_locations)
    try:
        _quote_only = _quote_only_locations(extracted_data, sov_locations)
    except Exception as _qo_err:
        logger.warning(f"_quote_only_locations failed (non-fatal): {_qo_err}")
        _quote_only = []
    extracted_data["locations"] = sov_locations + _quote_only
    if _quote_only:
        _lbls = "; ".join(", ".join(x for x in (q["address"], q["city"], q["state"]) if x) for q in _quote_only)
        logger.info(f"_enrich_with_sov: kept {len(_quote_only)} quote-only location(s): {_lbls}")
        _ws = extracted_data.get("warnings")
        if not isinstance(_ws, list):
            _ws = [_ws] if isinstance(_ws, str) and _ws.strip() else []
        _ws.append(f"Locations: on the quote schedule but not on the SOV, kept from the quote "
                   f"(add corporate name / TIV if needed): {_lbls}")
        extracted_data["warnings"] = _ws
    extracted_data["sov_totals"] = sov_data.get("totals", {})

    # Enrich DBA from SOV named_insured (e.g., "LV Hotels LLC - Latitude Apartment")
    sov_summary = sov_data.get("summary", {})
    sov_named = sov_summary.get("named_insured", "")
    ci = extracted_data.get("client_info", {})
    if sov_named and " - " in sov_named:
        parts = sov_named.split(" - ", 1)
        sov_dba = parts[1].strip()
        if not ci.get("dba"):
            ci["dba"] = sov_dba
        named_insureds = extracted_data.get("named_insureds", [])
        if named_insureds:
            first_ni = named_insureds[0]
            if isinstance(first_ni, dict) and not first_ni.get("dba"):
                first_ni["dba"] = sov_dba

    # Enrich GL schedule_of_classes with SOV address/brand data
    coverages = extracted_data.get("coverages", {})
    gl_cov = coverages.get("general_liability", {})
    sov_locs = sov_data.get("locations", [])
    if gl_cov and sov_locs:
        import re
        sov_lookup = {}
        sov_addr_lookup = {}  # address-based lookup for matching GL locations to SOV
        for loc in sov_locs:
            loc_num = loc.get("location_num", loc.get("building_num", 0))
            if loc_num:
                sov_lookup[str(loc_num)] = loc
            # Build address-based lookup (normalize for fuzzy matching)
            addr = (loc.get("address", "") or "").strip().lower()
            if addr:
                # Normalize common abbreviations
                addr_norm = re.sub(r'\b(road|rd|street|st|avenue|ave|drive|dr|boulevard|blvd|highway|hwy|lane|ln|pike|pk)\b', '', addr)
                addr_norm = re.sub(r'[^a-z0-9]', '', addr_norm)
                sov_addr_lookup[addr_norm] = loc

        classes = gl_cov.get("schedule_of_classes", [])
        if classes:
            for cls_entry in classes:
                if not isinstance(cls_entry, dict):
                    continue
                if not cls_entry.get("address") or not cls_entry.get("brand_dba"):
                    loc_str = str(cls_entry.get("location", ""))
                    loc_match = re.search(r"(\d+)", loc_str)
                    if loc_match:
                        loc_num = loc_match.group(1)
                        sov_loc = sov_lookup.get(loc_num)
                        if sov_loc:
                            if not cls_entry.get("address"):
                                addr = sov_loc.get("address", "")
                                city = sov_loc.get("city", "")
                                state = sov_loc.get("state", "")
                                if addr:
                                    cls_entry["address"] = f"{addr}, {city}, {state}" if city else addr
                            if not cls_entry.get("brand_dba"):
                                cls_entry["brand_dba"] = sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "")

        # PRIORITY: Merge additional_named_insureds from GPT extraction (carrier quote)
        # These come from the "Additional Named Insureds Schedule" on the carrier quote
        # and are the PRIMARY source — they should already be in named_insureds from _merge_extraction_results
        # but handle the case where they weren't merged yet (e.g., single-file extraction)
        additional_named = extracted_data.get("additional_named_insureds", [])
        if additional_named:
            existing_named_list = extracted_data.get("named_insureds", [])
            existing_named_keys = {(ni.get("name", "") if isinstance(ni, dict) else str(ni)).strip().lower()
                                   for ni in existing_named_list}
            added_count = 0
            for ani in additional_named:
                ani_name = (ani.get("name", "") if isinstance(ani, dict) else str(ani)).strip()
                if ani_name and ani_name.lower() not in existing_named_keys:
                    if isinstance(ani, dict):
                        ani["relationship"] = ani.get("relationship", "Additional Named Insured")
                    existing_named_list.append(ani)
                    existing_named_keys.add(ani_name.lower())
                    added_count += 1
            if added_count:
                extracted_data["named_insureds"] = existing_named_list
                logger.info(f"  Added {added_count} additional named insureds from carrier quote (primary source)")

        # SECONDARY: Enrich named_insureds from SOV corporate entities for GL-covered locations
        # ONLY pull named insureds for locations that appear on the liability quote
        # SKIP if carrier quote already provided additional_named_insureds (quote is authoritative)
        _quote_has_additional_ni = bool(extracted_data.get("additional_named_insureds"))
        if _quote_has_additional_ni:
            logger.info("  Skipping SOV named insured enrichment — carrier quote already provided additional_named_insureds (quote takes priority)")
        gl_location_nums = set()
        gl_addresses_norm = set()
        # Collect GL location identifiers from schedule_of_classes and designated_premises
        for cls_entry in gl_cov.get("schedule_of_classes", []):
            if isinstance(cls_entry, dict):
                loc_str = str(cls_entry.get("location", ""))
                loc_match = re.search(r"(\d+)", loc_str)
                if loc_match:
                    gl_location_nums.add(loc_match.group(1))
                # Also track by address
                cls_addr = (cls_entry.get("address", "") or "").strip().lower()
                if cls_addr:
                    cls_addr_norm = re.sub(r'\b(road|rd|street|st|avenue|ave|drive|dr|boulevard|blvd|highway|hwy|lane|ln|pike|pk)\b', '', cls_addr)
                    cls_addr_norm = re.sub(r'[^a-z0-9]', '', cls_addr_norm)
                    gl_addresses_norm.add(cls_addr_norm)
        for dp in gl_cov.get("designated_premises", []):
            dp_str = str(dp).strip().lower()
            dp_norm = re.sub(r'\b(road|rd|street|st|avenue|ave|drive|dr|boulevard|blvd|highway|hwy|lane|ln|pike|pk)\b', '', dp_str)
            dp_norm = re.sub(r'[^a-z0-9]', '', dp_norm)
            gl_addresses_norm.add(dp_norm)

        # FALLBACK: If GL quote exists but has few/no designated_premises or schedule addresses,
        # assume ALL locations from the SOV are GL-covered. This handles renewals where the
        # GL quote says "See attached for Schedule of Locations" but the attachment isn't in the PDF.
        _gl_has_sparse_data = (len(gl_location_nums) + len(gl_addresses_norm)) < 3
        if _gl_has_sparse_data and sov_locs:
            logger.info(f"GL has sparse location data ({len(gl_location_nums)} nums, {len(gl_addresses_norm)} addrs) "
                       f"— assuming all {len(sov_locs)} SOV locations are GL-covered")
            for loc in sov_locs:
                loc_num = str(loc.get("location_num", loc.get("building_num", 0)))
                gl_location_nums.add(loc_num)
                loc_addr = (loc.get("address", "") or "").strip().lower()
                if loc_addr:
                    loc_addr_norm = re.sub(r'\b(road|rd|street|st|avenue|ave|drive|dr|boulevard|blvd|highway|hwy|lane|ln|pike|pk)\b', '', loc_addr)
                    loc_addr_norm = re.sub(r'[^a-z0-9]', '', loc_addr_norm)
                    gl_addresses_norm.add(loc_addr_norm)

        # Match GL locations to SOV locations and collect corporate entities
        # Use fuzzy deduplication to avoid duplicates from carrier quote vs SOV
        existing_named_names = [ni.get("name", "").strip() if isinstance(ni, dict) else str(ni).strip()
                               for ni in extracted_data.get("named_insureds", [])]
        new_named_insureds = []
        seen_entities = []  # Use list for fuzzy matching

        for loc in sov_locs:
            loc_num = str(loc.get("location_num", loc.get("building_num", 0)))
            loc_addr = (loc.get("address", "") or "").strip().lower()
            loc_addr_norm = re.sub(r'\b(road|rd|street|st|avenue|ave|drive|dr|boulevard|blvd|highway|hwy|lane|ln|pike|pk)\b', '', loc_addr)
            loc_addr_norm = re.sub(r'[^a-z0-9]', '', loc_addr_norm)

            # Check if this SOV location is on the GL quote
            # NOTE: Previously filtered to only GL-matching locations, but every
            # SOV property is a named insured regardless of GL schedule extraction.
            # is_gl_location check removed to ensure ALL portfolio entities are captured.

            # Get corporate entity name from SOV
            corp_name = (loc.get("corporate_name") or loc.get("client_name") or "").strip()
            dba_name = (loc.get("dba") or loc.get("hotel_flag") or "").strip()
            # Fallback: if corp_name is empty but dba contains "LLC dba Brand", split it
            if not corp_name and dba_name and " dba " in dba_name.lower():
                parts = re.split(r'\s+dba\s+', dba_name, flags=re.IGNORECASE)
                if len(parts) == 2:
                    corp_name = parts[0].strip()
                    dba_name = parts[1].strip()

            # Only add entities that look like real corporate named insureds (LLC, Inc, Corp, etc.)
            # This prevents adding contractors, vendors, or property managers from SOV
            _corp_suffixes = ("llc", "inc", "corp", "ltd", "lp", "llp", "l.l.c", "l.p.", "company", "co.",
                              "hospitality", "hotel", "management", "properties", "enterprises", "group")
            is_corporate = any(sfx in corp_name.lower() for sfx in _corp_suffixes)
            if corp_name and is_corporate \
               and not _is_duplicate_named_insured(corp_name, existing_named_names) \
               and not _is_duplicate_named_insured(corp_name, seen_entities):
                new_named_insureds.append({
                    "name": corp_name,
                    "dba": dba_name,
                    "relationship": "Named Insured (from SOV)"
                })
                seen_entities.append(corp_name)
                logger.info(f"  SOV named insured enrichment: '{corp_name}' (DBA: '{dba_name}') "
                           f"from SOV location {loc_num} / {loc.get('address', '')}")
            elif corp_name:
                # Patch AA: the entity already exists (usually from the quote
                # extraction, which rarely captures the DBA). Backfill the DBA
                # from the SOV onto the existing entry instead of dropping it —
                # otherwise the first named insured shows no DBA while the
                # SOV-added siblings do (Lakeland Hotels LLC / Holiday Inn Express).
                if dba_name:
                    for _ni in extracted_data.get("named_insureds", []):
                        if (isinstance(_ni, dict)
                                and _entity_names_match(corp_name, (_ni.get("name") or "").strip())
                                and not (_ni.get("dba") or "").strip()):
                            _ni["dba"] = dba_name
                            logger.info(f"  SOV named insured DBA backfill: '{corp_name}' -> DBA '{dba_name}'")
                            break
                logger.info(f"  SOV named insured SKIPPED (duplicate): '{corp_name}' already exists in named insureds")

        if new_named_insureds:
            existing_list = extracted_data.get("named_insureds", [])
            extracted_data["named_insureds"] = existing_list + new_named_insureds
            logger.info(f"  Added {len(new_named_insureds)} named insureds from SOV for GL locations "
                       f"(total now: {len(extracted_data['named_insureds'])})")
        else:
            logger.info("  No new named insureds to add from SOV (none matched GL locations or all already present)")


# ─── Routes ───

@app.route("/")
def index():
    """Serve the main web interface."""
    return render_template("proposal_web.html")


@app.route("/api/drive-diagnostic")
def drive_diagnostic():
    """Diagnostic endpoint to test Google Drive API access directly."""
    import time as _time
    results = {"timestamp": datetime.now().isoformat(), "steps": []}

    # Step 1: Check env vars
    inbox_id = os.environ.get("LOSS_RUN_INBOX_FOLDER_ID", "").strip()
    sa_json_raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
    client_loss_runs_id = os.environ.get("CLIENT_LOSS_RUNS_FOLDER_ID", "").strip()
    accounts_id = os.environ.get("ACCOUNTS_FOLDER_ID", "").strip()
    results["inbox_folder_id"] = inbox_id
    results["client_loss_runs_folder_id"] = client_loss_runs_id or "NOT SET"
    results["accounts_folder_id"] = accounts_id or "NOT SET"
    results["dest_folder_used"] = client_loss_runs_id if client_loss_runs_id else (accounts_id if accounts_id else "NONE")
    results["sa_json_present"] = bool(sa_json_raw)
    results["sa_json_length"] = len(sa_json_raw)

    if not inbox_id:
        results["error"] = "LOSS_RUN_INBOX_FOLDER_ID not set"
        return jsonify(results), 500
    if not sa_json_raw:
        results["error"] = "GOOGLE_SERVICE_ACCOUNT_JSON not set"
        return jsonify(results), 500

    # Step 2: Parse service account JSON using the same robust parser as loss_run_organizer
    try:
        from loss_run_organizer import _parse_service_account_json
        sa_creds = _parse_service_account_json(sa_json_raw)
        if sa_creds:
            results["steps"].append("JSON parsed via loss_run_organizer parser")
        else:
            # Show first/last 100 chars for debugging
            results["sa_json_first_100"] = sa_json_raw[:100]
            results["sa_json_last_100"] = sa_json_raw[-100:]
            results["error"] = "loss_run_organizer._parse_service_account_json returned None"
            return jsonify(results), 500
    except Exception as e:
        results["sa_json_first_100"] = sa_json_raw[:100]
        results["sa_json_last_100"] = sa_json_raw[-100:]
        results["error"] = f"Parser import/call failed: {e}"
        return jsonify(results), 500

    results["client_email"] = sa_creds.get("client_email", "MISSING")

    # Step 3: Get access token
    try:
        import jwt as _jwt
        pk = sa_creds.get("private_key", "")
        if pk and '\n' not in pk and '\\n' in pk:
            sa_creds["private_key"] = pk.replace('\\n', '\n')
        now = int(_time.time())
        payload = {
            "iss": sa_creds["client_email"],
            "scope": "https://www.googleapis.com/auth/drive https://www.googleapis.com/auth/spreadsheets",
            "aud": "https://oauth2.googleapis.com/token",
            "iat": now, "exp": now + 3600,
        }
        signed_jwt = _jwt.encode(payload, sa_creds["private_key"], algorithm="RS256")
        import requests as _req
        token_resp = _req.post("https://oauth2.googleapis.com/token", data={
            "grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer",
            "assertion": signed_jwt,
        }, timeout=15)
        token_resp.raise_for_status()
        access_token = token_resp.json()["access_token"]
        results["steps"].append(f"Got access token (len={len(access_token)})")
    except Exception as e:
        results["error"] = f"Auth failed: {e}"
        return jsonify(results), 500

    headers = {"Authorization": f"Bearer {access_token}"}

    # Step 4: Check folder metadata
    try:
        import requests as _req
        folder_resp = _req.get(
            f"https://www.googleapis.com/drive/v3/files/{inbox_id}",
            headers=headers, params={"fields": "id,name,mimeType"}, timeout=15
        )
        results["folder_metadata_status"] = folder_resp.status_code
        if folder_resp.status_code == 200:
            results["folder_metadata"] = folder_resp.json()
            results["steps"].append(f"Folder accessible: {folder_resp.json().get('name')}")
        else:
            results["folder_metadata_error"] = folder_resp.text
            results["steps"].append(f"Folder access failed: {folder_resp.status_code}")
    except Exception as e:
        results["steps"].append(f"Folder check exception: {e}")

    # Step 5: List files in folder
    try:
        import requests as _req
        q = f"'{inbox_id}' in parents and trashed = false"
        list_resp = _req.get(
            "https://www.googleapis.com/drive/v3/files",
            headers=headers,
            params={"q": q, "fields": "files(id,name,mimeType)", "pageSize": 100},
            timeout=30
        )
        results["file_list_status"] = list_resp.status_code
        if list_resp.status_code == 200:
            files = list_resp.json().get("files", [])
            results["file_count"] = len(files)
            results["files"] = [{"name": f["name"], "mimeType": f.get("mimeType", "")} for f in files[:30]]
            results["steps"].append(f"Listed {len(files)} files")
        else:
            results["file_list_error"] = list_resp.text
            results["steps"].append(f"File list failed: {list_resp.status_code}")
    except Exception as e:
        results["steps"].append(f"File list exception: {e}")

    # Step 6: Also try with supportsAllDrives for comparison
    try:
        import requests as _req
        q2 = f"'{inbox_id}' in parents and trashed = false"
        list_resp2 = _req.get(
            "https://www.googleapis.com/drive/v3/files",
            headers=headers,
            params={
                "q": q2, "fields": "files(id,name,mimeType)", "pageSize": 100,
                "corpora": "allDrives", "supportsAllDrives": "true",
                "includeItemsFromAllDrives": "true"
            },
            timeout=30
        )
        if list_resp2.status_code == 200:
            files2 = list_resp2.json().get("files", [])
            results["allDrives_file_count"] = len(files2)
            results["steps"].append(f"allDrives query: {len(files2)} files")
        else:
            results["allDrives_error"] = list_resp2.text
            results["steps"].append(f"allDrives query failed: {list_resp2.status_code}")
    except Exception as e:
        results["steps"].append(f"allDrives exception: {e}")

    return jsonify(results)


@app.route("/api/organize")
def organize_endpoint():
    """Trigger loss run organization from the web process (bypasses bot subprocess)."""
    try:
        from loss_run_organizer import organize_loss_runs
        logger.info("[ORGANIZE-WEB] Starting organize_loss_runs from web endpoint")
        results = organize_loss_runs()
        logger.info(f"[ORGANIZE-WEB] Results: {json.dumps(results, default=str)[:2000]}")
        return jsonify(results)
    except Exception as e:
        logger.error(f"[ORGANIZE-WEB] Exception: {e}", exc_info=True)
        return jsonify({"error": str(e)}), 500


@app.route("/api/cleanup-folders")
def cleanup_folders_endpoint():
    """Merge duplicate client folders and delete empty shells."""
    try:
        from loss_run_organizer import _get_access_token
        import requests as http_req

        CLIENT_LOSS_RUNS_FOLDER_ID = os.environ.get(
            "CLIENT_LOSS_RUNS_FOLDER_ID", "1v2-Y9pKIY4_Jh3X2_ZJOCB7XdNLptS8x"
        )

        # Merge rules: aliases -> canonical
        MERGE_GROUPS = [
            {
                "canonical": "Dalwadi Hospitality Management, LLC",
                "aliases": ["DALWADI HOSPITALITY"],
            },
            {
                "canonical": "Kautilya Management LLC",
                "aliases": [
                    "KAUTILYA MANAGMENT LLC",
                    "Kautilya Columbus Hotel LLC",
                    "Kautilya Hotel Group, LLC",
                    "Kautilya Management LLC; Vinit",
                ],
            },
            {
                "canonical": "Pride Management, Inc.",
                "aliases": ["Pride Management Inc."],
            },
            {
                "canonical": "Star Owner LLC dba Hyatt Place",
                "aliases": ["Star Owner, LLC"],
            },
            {
                "canonical": "Sandalwood Hotel LLC dba America's Best Value Inn",
                "aliases": ["Sandalwood Hotel LLC Company"],
            },
        ]

        token = _get_access_token()
        if not token:
            return jsonify({"error": "Could not get access token"}), 500
        hdrs = {"Authorization": f"Bearer {token}"}

        def _list(folder_id, mime_type=None):
            q = f"'{folder_id}' in parents and trashed = false"
            if mime_type:
                q += f" and mimeType = '{mime_type}'"
            items = []
            pt = None
            while True:
                p = {"q": q, "fields": "nextPageToken,files(id,name,mimeType,parents)", "pageSize": 200}
                if pt:
                    p["pageToken"] = pt
                r = http_req.get("https://www.googleapis.com/drive/v3/files", headers=hdrs, params=p)
                r.raise_for_status()
                d = r.json()
                items.extend(d.get("files", []))
                pt = d.get("nextPageToken")
                if not pt:
                    break
            return items

        def _move(file_id, old_parent, new_parent):
            r = http_req.patch(
                f"https://www.googleapis.com/drive/v3/files/{file_id}",
                headers=hdrs,
                params={"addParents": new_parent, "removeParents": old_parent},
            )
            r.raise_for_status()

        def _find_or_create(name, parent_id):
            q = f"'{parent_id}' in parents and name = '{name}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
            r = http_req.get("https://www.googleapis.com/drive/v3/files", headers=hdrs, params={"q": q, "fields": "files(id,name)"})
            r.raise_for_status()
            files = r.json().get("files", [])
            if files:
                return files[0]["id"]
            r = http_req.post("https://www.googleapis.com/drive/v3/files", headers=hdrs,
                            json={"name": name, "mimeType": "application/vnd.google-apps.folder", "parents": [parent_id]})
            r.raise_for_status()
            return r.json()["id"]

        def _move_recursive(src_id, dst_id):
            moved = 0
            children = _list(src_id)
            for ch in children:
                if ch["mimeType"] == "application/vnd.google-apps.folder":
                    sub_dst = _find_or_create(ch["name"], dst_id)
                    moved += _move_recursive(ch["id"], sub_dst)
                else:
                    _move(ch["id"], src_id, dst_id)
                    moved += 1
            return moved

        def _delete_recursive(folder_id):
            children = _list(folder_id)
            for ch in children:
                if ch["mimeType"] == "application/vnd.google-apps.folder":
                    _delete_recursive(ch["id"])
                else:
                    http_req.delete(f"https://www.googleapis.com/drive/v3/files/{ch['id']}", headers=hdrs)
            http_req.delete(f"https://www.googleapis.com/drive/v3/files/{folder_id}", headers=hdrs)

        # Get all folders
        folders = _list(CLIENT_LOSS_RUNS_FOLDER_ID, mime_type="application/vnd.google-apps.folder")
        folder_map = {f["name"]: f["id"] for f in folders}
        results = {"merged": [], "deleted": [], "errors": [], "final_folders": []}

        for group in MERGE_GROUPS:
            canonical_name = group["canonical"]
            canonical_id = folder_map.get(canonical_name)
            if not canonical_id:
                results["errors"].append(f"Canonical folder '{canonical_name}' not found")
                continue
            for alias in group["aliases"]:
                alias_id = folder_map.get(alias)
                if not alias_id:
                    continue
                try:
                    moved = _move_recursive(alias_id, canonical_id)
                    results["merged"].append({"from": alias, "to": canonical_name, "files_moved": moved})
                    _delete_recursive(alias_id)
                    results["deleted"].append(alias)
                except Exception as e:
                    results["errors"].append(f"Error merging '{alias}': {str(e)}")

        # Get final state
        final = _list(CLIENT_LOSS_RUNS_FOLDER_ID, mime_type="application/vnd.google-apps.folder")
        results["final_folders"] = sorted([f["name"] for f in final])
        results["total_folders"] = len(final)

        return jsonify(results)
    except Exception as e:
        logger.error(f"[CLEANUP] Exception: {e}", exc_info=True)
        return jsonify({"error": str(e)}), 500


@app.route("/api/session", methods=["POST"])
def create_session():
    """Create a new proposal session."""
    session_id = str(uuid.uuid4())[:8]
    client_name = request.json.get("client_name", "")
    if not client_name:
        return jsonify({"error": "Client name is required"}), 400

    session_dir = os.path.join(UPLOAD_DIR, session_id)
    os.makedirs(session_dir, exist_ok=True)

    session_data = {
        "client_name": client_name,
        "session_dir": session_dir,
        "files": [],
        "extracted_data": None,
        "sov_data": None,
        "status": "created",
        "created_at": datetime.now().isoformat(),
    }
    _set_session(session_id, session_data)

    return jsonify({"session_id": session_id, "client_name": client_name})


def _convert_xlsb_to_xlsx(xlsb_path):
    """Transcribe an .xlsb (Excel Binary) workbook to .xlsx so openpyxl can read it."""
    from pyxlsb import open_workbook as _open_xlsb
    import openpyxl as _oxl
    out_path = os.path.splitext(xlsb_path)[0] + ".xlsx"
    wb_out = _oxl.Workbook()
    wb_out.remove(wb_out.active)
    with _open_xlsb(xlsb_path) as wb_in:
        for _sn in wb_in.sheets:
            ws_out = wb_out.create_sheet(title=str(_sn)[:31])
            with wb_in.get_sheet(_sn) as ws_in:
                for _row in ws_in.rows():
                    for _cell in _row:
                        if _cell.v is not None:
                            ws_out.cell(row=_cell.r + 1, column=_cell.c + 1, value=_cell.v)
    wb_out.save(out_path)
    return out_path

@app.route("/api/upload/<session_id>", methods=["POST"])
def upload_files(session_id):
    """Upload files (PDFs and Excel SOVs) to a session."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    if "files" not in request.files:
        return jsonify({"error": "No files uploaded"}), 400

    uploaded = []
    for f in request.files.getlist("files"):
        if not f.filename:
            continue
        ext = Path(f.filename).suffix.lower()
        if ext not in (".pdf", ".xlsx", ".xls", ".xlsb", ".csv", ".jpg", ".jpeg", ".png"):
            continue

        safe_name = f"{uuid.uuid4().hex[:8]}_{f.filename}"
        save_path = os.path.join(session["session_dir"], safe_name)
        f.save(save_path)
        if ext == ".xlsb":
            try:
                _conv_path = _convert_xlsb_to_xlsx(save_path)
                os.remove(save_path)
                save_path = _conv_path
                ext = ".xlsx"
                logger.info(f"Converted .xlsb upload to .xlsx: {save_path}")
            except Exception as _xe:
                logger.warning(f"xlsb conversion failed: {_xe}")
                continue

        if ext == ".pdf":
            file_type = "pdf"
        elif ext in (".jpg", ".jpeg", ".png"):
            file_type = "image"
        else:
            file_type = "excel"
        file_info = {
            "filename": f.filename,
            "path": save_path,
            "type": file_type,
            "size": os.path.getsize(save_path),
        }

        # Check if Excel file is an SOV
        file_info["is_sov"] = False
        if file_type == "excel" and ext in (".xlsx", ".xls"):
            try:
                sov_check = is_sov_file(save_path)
                logger.info(f"SOV check for {f.filename}: {sov_check}")
                file_info["is_sov"] = sov_check
            except Exception as e:
                logger.warning(f"SOV check failed for {f.filename}: {e}")

        session["files"].append(file_info)
        uploaded.append({
            "filename": f.filename,
            "type": file_type,
            "is_sov": file_info.get("is_sov", False),
            "size": file_info["size"],
        })

    _set_session(session_id, session)
    return jsonify({"uploaded": uploaded, "total_files": len(session["files"])})


def _run_extraction(session_id):
    """Background worker: extract and structure data from all uploaded files."""
    session = _get_session(session_id)
    if not session:
        return

    extractor = ProposalExtractor()

    try:
        # Process SOV files first — keep all, pick best
        all_sov_results = []
        for file_info in session["files"]:
            if file_info.get("is_sov"):
                logger.info(f"Parsing SOV: {file_info['filename']}")
                sov_data = parse_sov(file_info["path"])
                if "error" not in sov_data:
                    sov_data = aggregate_locations(sov_data)
                    sov_data["_source_filename"] = file_info["filename"]
                    all_sov_results.append(sov_data)
                    logger.info(f"SOV parsed: {len(sov_data.get('locations', []))} locations, "
                                f"TIV={sov_data.get('totals', {}).get('tiv', 0)}")

        # Location master = the HUB Hospitality SOV (every hotel, corporate names, DBAs - all
        # the liability-side information); property SOV = the Amwins / carrier SOV with the
        # highest TIV (property section, TIVs). Merged by address. See _select_sov_roles.
        pipeline_sov, property_sov = _select_sov_roles(all_sov_results)
        session["sov_notes"] = []
        if pipeline_sov is not None and property_sov is not None and pipeline_sov is not property_sov:
            logger.info(f"SOV roles: locations from {pipeline_sov.get('_source_filename', '?')} "
                        f"({len(pipeline_sov.get('locations', []))} locs), TIV from "
                        f"{property_sov.get('_source_filename', '?')} "
                        f"(${(property_sov.get('totals', {}) or {}).get('tiv', 0) or 0:,.0f})")
            session["sov_data"] = _merge_sov_data(pipeline_sov, property_sov)
            session["pipeline_sov"] = pipeline_sov
            session["sov_notes"].append(
                f"SOV: locations, corporate names and DBAs from '{pipeline_sov.get('_source_filename', '?')}' "
                f"({len(pipeline_sov.get('locations', []))} locations); TIV from "
                f"'{property_sov.get('_source_filename', '?')}'.")
            _unmatched = session["sov_data"].get("_tiv_only_added") or []
            if _unmatched:
                session["sov_notes"].append(
                    "SOV: on the TIV SOV but not on the location SOV, added from the TIV SOV: "
                    + "; ".join(_unmatched))
        elif pipeline_sov is not None:
            session["sov_data"] = pipeline_sov
            if len(all_sov_results) > 1:
                session["sov_notes"].append(
                    f"SOV: {len(all_sov_results)} SOVs uploaded; locations and TIV from "
                    f"'{pipeline_sov.get('_source_filename', '?')}' "
                    f"({len(pipeline_sov.get('locations', []))} locations).")

        if session.get("sov_data"):
            logger.info(f"Final SOV: {len(session['sov_data'].get('locations', []))} locations, "
                        f"TIV={session['sov_data'].get('totals', {}).get('tiv', 0)}")


        # Step 1: Extract text        # Step 1: Extract text from ALL files first (fast, no GPT calls)
        all_pdf_texts = []
        all_excel_data = []
        total_files = len([f for f in session["files"] if not f.get("is_sov")])
        processed = 0
        for file_info in session["files"]:
            if file_info["type"] == "pdf":
                logger.info(f"Extracting text from PDF: {file_info['filename']}")
                text = extractor.extract_pdf_text(file_info["path"])
                if text:
                    all_pdf_texts.append({"filename": file_info["filename"], "text": text})
                    logger.info(f"  -> {len(text)} chars extracted")
                    processed += 1
                    session["extract_progress"] = f"Extracted {processed}/{total_files} files"
                    _set_session(session_id, session)
                else:
                    logger.warning(f"No text from {file_info['filename']}")
                    processed += 1
            elif file_info["type"] == "image":
                # Convert image to text via GPT Vision
                logger.info(f"Processing image file: {file_info['filename']}")
                try:
                    import base64
                    with open(file_info["path"], "rb") as img_f:
                        img_b64 = base64.b64encode(img_f.read()).decode("utf-8")
                    ext = Path(file_info["filename"]).suffix.lower()
                    mime = "image/jpeg" if ext in (".jpg", ".jpeg") else "image/png"
                    from openai import OpenAI
                    client = OpenAI()
                    resp = client.chat.completions.create(
                        model=os.environ.get("OPENAI_MINI_MODEL", "gpt-5.6-luna"),  # Patch Z: was gpt-4.1-mini with 4K cap — dense dec pages truncated
                        messages=[{"role": "user", "content": [
                            {"type": "text", "text": "Extract ALL text from this insurance document image. Preserve structure, numbers, and formatting."},
                            {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{img_b64}", "detail": "high"}}
                        ]}],
                        max_completion_tokens=8000
                    )
                    img_text = resp.choices[0].message.content
                    if img_text:
                        all_pdf_texts.append({"filename": file_info["filename"], "text": img_text})
                        logger.info(f"  -> {len(img_text)} chars extracted from image")
                except Exception as e:
                    logger.warning(f"Image extraction failed for {file_info['filename']}: {e}")
            elif file_info["type"] == "excel" and not file_info.get("is_sov"):
                logger.info(f"Extracting Excel: {file_info['filename']}")
                data = extractor.extract_excel_data(file_info["path"])
                if data:
                    all_excel_data.append({"filename": file_info["filename"], "data": data})

        if not all_pdf_texts and not all_excel_data:
            # If only SOV was uploaded (no quote PDFs), create basic data from SOV
            if session.get("sov_data"):
                logger.info("SOV-only upload: creating basic data from SOV without GPT")
                merged_data = {
                    "client_info": {"named_insured": session["client_name"]},
                    "coverages": {},
                    "locations": [],
                    "named_insureds": [],
                    "client_name": session["client_name"],
                }
            else:
                session["status"] = "error"
                session["extract_error"] = "No data could be extracted from the uploaded files"
                _set_session(session_id, session)
                return
        else:
            # Step 2: Single combined GPT call for ALL files at once
            session["extract_progress"] = "Analyzing with AI... this usually takes 4-7 minutes"
            _set_session(session_id, session)
            logger.info(f"Sending {len(all_pdf_texts)} PDFs + {len(all_excel_data)} Excel files to GPT in single call")

            def _extract_progress(msg):
                # The page shows this line while it waits (a second read of a large submission).
                session["extract_progress"] = msg
                _set_session(session_id, session)

            merged_data = extractor.structure_insurance_data(
                all_pdf_texts, all_excel_data, session["client_name"], progress=_extract_progress
            )

            if not merged_data or "error" in merged_data:
                session["status"] = "error"
                session["extract_error"] = (merged_data.get("error", "Unknown extraction error")
                                            if merged_data else "No data extracted")
                _set_session(session_id, session)
                return

        _normalize_coverages(merged_data)

        # Enrich with SOV data
        has_sov = session.get("sov_data") is not None
        logger.info(f"SOV enrichment check: has_sov={has_sov}, "
                    f"sov_locations={len(session['sov_data'].get('locations', [])) if has_sov else 0}, "
                    f"gpt_locations={len(merged_data.get('locations', []))}")
        if session.get("sov_data"):
            _enrich_with_sov(merged_data, session["sov_data"])
            if session.get("sov_notes"):
                _ws = merged_data.get("warnings")
                if not isinstance(_ws, list):
                    _ws = [_ws] if isinstance(_ws, str) and _ws.strip() else []
                merged_data["warnings"] = _ws + list(session["sov_notes"])
            logger.info(f"After enrichment: {len(merged_data.get('locations', []))} locations, "
                        f"first loc name='{merged_data.get('locations', [{}])[0].get('name', '')}', "
                        f"first loc tiv={merged_data.get('locations', [{}])[0].get('tiv', 0)}")

        # An umbrella program's sponsor (Paramount Real Estate Group, Inc. on Great Point member
        # quotes) is never one of the client's named insureds - filter again after enrichment.
        try:
            from program_sponsor import scrub_program_sponsors
            _sp_removed = scrub_program_sponsors(merged_data)
            if _sp_removed:
                logger.info(f"Program sponsor filter after enrichment: removed {_sp_removed}")
        except Exception as _sp_err:
            logger.warning(f"Program sponsor filter failed (non-fatal): {_sp_err}")

        # Fallback: populate location name/tiv from GPT extraction when no SOV
        if not session.get("sov_data"):
            locations = merged_data.get("locations", [])
            client_name = merged_data.get("client_info", {}).get("named_insured", "")
            prop_data = merged_data.get("coverages", {}).get("property", {})
            # Parse TIV from property coverage; try multiple shapes the extractor may emit
            import re as _re_tiv
            def _parse_money(v):
                if v is None or v == "":
                    return 0.0
                if isinstance(v, (int, float)):
                    return float(v)
                m = _re_tiv.search(r'[\$]?([\d,]+(?:\.\d+)?)', str(v))
                if not m:
                    return 0.0
                try:
                    return float(m.group(1).replace(",", ""))
                except (ValueError, TypeError):
                    return 0.0
            # TIV = Building + BPP + Business Income (hard rule: always sum components)
            prop_tiv = 0.0
            # Source 1: sum Building + BPP/Contents + Business Income from limits[]
            if isinstance(prop_data.get("limits"), list):
                _sum = 0.0
                for _lim in prop_data.get("limits", []):
                    if not isinstance(_lim, dict):
                        continue
                    _desc = str(_lim.get("description") or "").lower()
                    if any(k in _desc for k in ("building", "personal property", "bpp", "contents", "business income", "rents", "rental")):
                        _sum += _parse_money(_lim.get("limit"))
                if _sum > 0:
                    prop_tiv = _sum
            # Source 2: sum building_value + bpp_value + business_income across coverage_by_location[*]
            if not prop_tiv and isinstance(prop_data.get("coverage_by_location"), list):
                _sum = 0.0
                for _cbl in prop_data.get("coverage_by_location", []):
                    if not isinstance(_cbl, dict):
                        continue
                    _sum += _parse_money(_cbl.get("building_value"))
                    _sum += _parse_money(_cbl.get("bpp_value"))
                    _sum += _parse_money(_cbl.get("business_income"))
                if _sum > 0:
                    prop_tiv = _sum
            # Final fallback: extracted tiv field (may exclude BI if carrier reported Building+BPP only)
            if not prop_tiv:
                prop_tiv = _parse_money(prop_data.get("tiv"))
            # Synthesize a single location when GPT returned none (e.g., Tower Hill PREMISES AND BUILDINGS
            # section that earlier prompt revisions did not recognize, or any single-property quote whose
            # schedule page was pruned). Safer to emit one row seeded from property coverage than to leave
            # the proposal with 0 locations.
            if not locations:
                _syn_name = (client_name or "").strip()
                _syn_addr = ""
                for _fld in ("address", "property_address", "location_address"):
                    _val = prop_data.get(_fld) if isinstance(prop_data, dict) else None
                    if _val:
                        _syn_addr = str(_val).strip()
                        break
                if _syn_name or prop_tiv:
                    locations.append({
                        "number": "1",
                        "name": _syn_name or "Insured Property",
                        "corporate_entity": _syn_name,
                        "address": _syn_addr,
                        "city": "",
                        "state": "",
                        "zip": "",
                        "description": "Hotel/Motel",
                        "tiv": prop_tiv or 0,
                    })
                    merged_data["locations"] = locations
                    logger.info(f"No-SOV fallback: synthesized 1 location from property coverage "
                                f"(name={_syn_name!r}, tiv={prop_tiv})")
            for loc in locations:
                # Fill name if missing: use GPT-extracted name, corporate_entity, or client name
                if not loc.get("name"):
                    loc["name"] = (loc.get("corporate_entity") or client_name or "").strip()
                # Fill address/city/state/zip if missing: try property.coverage_by_location[0], then property.address
                if not (loc.get("address") or loc.get("city") or loc.get("state")):
                    _addr_full = ""
                    _cbl = prop_data.get("coverage_by_location") if isinstance(prop_data, dict) else None
                    if isinstance(_cbl, list) and _cbl and isinstance(_cbl[0], dict):
                        _addr_full = str(_cbl[0].get("address") or "").strip()
                    if not _addr_full:
                        for _fld in ("address", "property_address", "location_address"):
                            _v = prop_data.get(_fld) if isinstance(prop_data, dict) else None
                            if _v:
                                _addr_full = str(_v).strip()
                                break
                    if not _addr_full:
                        # Fallback: client_info mailing/property/address fields
                        _ci = merged_data.get("client_info") if isinstance(merged_data, dict) else None
                        if isinstance(_ci, dict):
                            for _cif in ("property_address", "address"):
                                _v = _ci.get(_cif)
                                if _v and "PO BOX" not in str(_v).upper() and "P.O. BOX" not in str(_v).upper():
                                    _addr_full = str(_v).strip()
                                    break
                    if not _addr_full:
                        # Fallback: GL designated_premises or schedule_of_classes address
                        _gl = merged_data.get("general_liability") if isinstance(merged_data, dict) else None
                        if isinstance(_gl, dict):
                            _dp = _gl.get("designated_premises")
                            if isinstance(_dp, list) and _dp:
                                _first_dp = _dp[0]
                                if isinstance(_first_dp, dict):
                                    _addr_full = str(_first_dp.get("address") or "").strip()
                                elif isinstance(_first_dp, str):
                                    _addr_full = _first_dp.strip()
                            elif isinstance(_dp, str):
                                _addr_full = _dp.strip()
                            if not _addr_full:
                                _soc = _gl.get("schedule_of_classes")
                                if isinstance(_soc, list) and _soc and isinstance(_soc[0], dict):
                                    _addr_full = str(_soc[0].get("address") or "").strip()
                    if _addr_full:
                        import re as _re_addr
                        _m = _re_addr.match(r'^(.+?),\s*(.+?),\s*([A-Z]{2})\s*(\d{5}(?:-\d{4})?)?', _addr_full)
                        if _m:
                            loc["address"] = loc.get("address") or _m.group(1).strip()
                            loc["city"] = loc.get("city") or _m.group(2).strip()
                            loc["state"] = loc.get("state") or _m.group(3).strip()
                            if _m.group(4):
                                loc["zip"] = loc.get("zip") or _m.group(4).strip()
                        else:
                            loc["address"] = loc.get("address") or _addr_full
                # Fill tiv if missing: use GPT-extracted tiv, or property coverage tiv for single-loc
                loc_tiv = loc.get("tiv", 0) or 0
                if isinstance(loc_tiv, str):
                    tiv_m = _re_tiv.search(r'[\$]?([\d,]+)', loc_tiv)
                    loc_tiv = float(tiv_m.group(1).replace(",", "")) if tiv_m else 0
                if not loc_tiv and len(locations) == 1 and prop_tiv > 0:
                    loc_tiv = prop_tiv
                loc["tiv"] = loc_tiv
            if locations:
                logger.info(f"No-SOV fallback: {len(locations)} locations, "
                            f"first name='{locations[0].get('name', '')}', "
                            f"first tiv={locations[0].get('tiv', 0)}")

        # Liability locations: when the GL quote printed its own Schedule of Locations and the
        # account has hotels that are not on it, say so on the review screen (Downtown Ocala).
        try:
            from gl_premises_audit import locations_review_note
            _ln = locations_review_note(merged_data)
            if _ln:
                logger.info(f"Review note: {_ln[:200]}")
        except Exception as _ln_err:
            logger.warning(f"Liability locations note skipped (non-fatal): {_ln_err}")

        session["extracted_data"] = merged_data
        session["status"] = "extracted"
        _set_session(session_id, session)
        logger.info(f"Extraction complete for session {session_id}")

    except Exception as e:
        logger.exception(f"Extraction failed: {e}")
        session["status"] = "error"
        session["extract_error"] = f"Extraction failed: {str(e)}"
        _set_session(session_id, session)


@app.route("/api/extract/<session_id>", methods=["POST"])
def extract_data(session_id):
    """Start extraction in a background thread and return immediately.
    
    The frontend polls GET /api/extract/<session_id>/status for completion.
    This avoids Railway's proxy timeout (~100s) for long-running extractions.
    """
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    if not session["files"]:
        return jsonify({"error": "No files uploaded yet"}), 400

    if session.get("status") == "extracting":
        return jsonify({"status": "extracting", "message": "Extraction already in progress"})

    session["status"] = "extracting"
    session["extract_error"] = None
    _set_session(session_id, session)

    # Start extraction in background thread
    thread = threading.Thread(target=_run_extraction, args=(session_id,), daemon=True)
    thread.start()
    logger.info(f"Started background extraction for session {session_id}")

    return jsonify({"status": "extracting", "message": "Extraction started"})


@app.route("/api/extract/<session_id>/status", methods=["GET"])
def extract_status(session_id):
    """Poll extraction status. Returns data when complete."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    status = session.get("status", "unknown")

    if status == "extracting":
        progress = session.get("extract_progress", "Processing files...")
        return jsonify({"status": "extracting", "progress": progress})

    if status == "error":
        error_msg = session.get("extract_error", "Unknown error")
        return jsonify({"status": "error", "error": error_msg}), 400

    if status == "extracted":
        merged_data = session.get("extracted_data", {})
        summary = _build_review_summary(merged_data)
        return jsonify({
            "status": "extracted",
            "summary": summary,
            "data": merged_data,
        })

    return jsonify({"status": status})


@app.route("/api/update/<session_id>", methods=["POST"])
def update_data(session_id):
    """Update the extracted data with user edits."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    updated_data = request.json.get("data")
    if not updated_data:
        return jsonify({"error": "No data provided"}), 400

    # Preserve sov_data from the session (it's large and not edited in the UI)
    if session.get("sov_data") and "sov_data" not in updated_data:
        existing_data = session.get("extracted_data", {})
        if existing_data:
            updated_data["sov_data"] = existing_data.get("sov_data")

    session["extracted_data"] = updated_data
    session["status"] = "reviewed"
    _set_session(session_id, session)

    return jsonify({"status": "updated"})


@app.route("/api/template/<session_id>", methods=["POST"])
def apply_template(session_id):
    """Build the Starr property and/or PartnerRe umbrella coverages from the program templates
    (program_templates.py, Oct 15 2026). Body: {"inputs": {...}, "data": <current review data>?}.
    Deterministic, no AI. Returns the updated data plus the template notes."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404
    body = request.json or {}
    inputs = body.get("inputs") or {}
    data = body.get("data") or session.get("extracted_data")
    if not isinstance(data, dict):
        return jsonify({"error": "No extracted data available. Run extraction first."}), 400
    if not ((inputs.get("property") or {}).get("enabled") or (inputs.get("umbrella") or {}).get("enabled")
            or data.get("program_templates")):
        return jsonify({"error": "Select Starr Property and/or PartnerRe Umbrella"}), 400
    _normalize_coverages(data)
    if session.get("sov_data") and not data.get("sov_data"):
        existing = session.get("extracted_data") or {}
        if existing.get("sov_data"):
            data["sov_data"] = existing.get("sov_data")
    try:
        from program_templates import apply_program_templates
        notes = apply_program_templates(data, inputs, session.get("sov_data"))
    except Exception as e:
        logger.exception(f"Program template failed: {e}")
        return jsonify({"error": f"Program template failed: {str(e)}"}), 500
    session["extracted_data"] = data
    session["template_inputs"] = inputs
    _set_session(session_id, session)
    logger.info(f"Program templates applied for session {session_id}: "
                f"property={bool((inputs.get('property') or {}).get('enabled'))} "
                f"umbrella={bool((inputs.get('umbrella') or {}).get('enabled'))} notes={len(notes)}")
    return jsonify({"status": "ok", "data": data, "notes": notes,
                    "summary": _build_review_summary(data)})


@app.route("/api/generate/<session_id>", methods=["POST"])
def generate_doc(session_id):
    """Generate the DOCX proposal from the (possibly edited) extracted data."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    if not session.get("extracted_data"):
        return jsonify({"error": "No extracted data available. Run extraction first."}), 400

    session["status"] = "generating"
    _set_session(session_id, session)

    try:
        client_name = session["client_name"].replace(" ", "_").replace("/", "-")
        timestamp = datetime.now().strftime("%Y%m%d")
        # A read can be generated more than once (Back to Review & Edit on the download screen),
        # for instance with carrier names and then without. The version without them carries it
        # in the file name, so the two downloads cannot be mistaken for each other.
        import carrier_names
        _name_tag = "_No_Carrier_Names" if carrier_names.is_on(session["extracted_data"]) else ""
        docx_filename = f"Proposal_{client_name}_{timestamp}{_name_tag}.docx"
        docx_path = os.path.join(session["session_dir"], docx_filename)

        # Map web UI expiring premiums into the format the generator expects
        gen_data = session["extracted_data"]

        # Normalise the extractor's JSON shapes (nulls, bare strings, single objects)
        # before anything below reads them with .get()/.strip()/len()
        _sanitize_for_render(gen_data)

        # SAFETY: Ensure sov_data is always available for the generator
        # The web UI doesn't send sov_data back, so it must be preserved from the session
        if not gen_data.get("sov_data") and session.get("sov_data"):
            gen_data["sov_data"] = session["sov_data"]
            logger.info(f"Injected sov_data from session: {len(session['sov_data'].get('locations', []))} locations")
        elif gen_data.get("sov_data"):
            logger.info(f"sov_data already in gen_data: {len(gen_data['sov_data'].get('locations', []))} locations")
        else:
            logger.warning("No sov_data available for proposal generation")
        if gen_data.get("expiring_premiums_data"):
            gen_data["expiring_premiums"] = gen_data["expiring_premiums_data"]
            logger.info(f"Mapped expiring premiums: {gen_data['expiring_premiums']}")
        
        # Normalize workers_compensation -> workers_comp for generator compatibility
        covs = gen_data.get("coverages", {})
        if "workers_compensation" in covs and "workers_comp" not in covs:
            covs["workers_comp"] = covs.pop("workers_compensation")
        # Also normalize in expiring_premiums
        ep = gen_data.get("expiring_premiums", {})
        if isinstance(ep, dict) and "workers_compensation" in ep and "workers_comp" not in ep:
            ep["workers_comp"] = ep.pop("workers_compensation")
        
        # Normalize excess_liability / excess variants -> umbrella layer keys
        # The GPT extractor may return excess layers with various key names
        _excess_aliases = ["excess_liability", "excess", "excess_layer_2", "excess_layer_3",
                           "2nd_excess", "second_excess", "3rd_excess", "third_excess"]
        for alias in _excess_aliases:
            if alias in covs:
                # Map to the next available umbrella layer slot
                if "umbrella" not in covs:
                    covs["umbrella"] = covs.pop(alias)
                    logger.info(f"Normalized {alias} -> umbrella")
                elif "umbrella_layer_2" not in covs:
                    covs["umbrella_layer_2"] = covs.pop(alias)
                    logger.info(f"Normalized {alias} -> umbrella_layer_2")
                elif "umbrella_layer_3" not in covs:
                    covs["umbrella_layer_3"] = covs.pop(alias)
                    logger.info(f"Normalized {alias} -> umbrella_layer_3")
                else:
                    logger.warning(f"All umbrella slots full, cannot map {alias}")

        # Run validation checks before generating
        validation = validate_extraction(gen_data, session.get("sov_data"))
        if validation["corrections"]:
            logger.info(f"Auto-corrections applied: {validation['corrections']}")
        if validation["warnings"]:
            logger.warning(f"Validation warnings: {validation['warnings']}")
        if validation["errors"]:
            logger.error(f"Validation errors: {validation['errors']}")
        
        generate_proposal(gen_data, docx_path)
        # what the "remove carrier names" option did (carrier_names.py); None when it is off
        _names_report = gen_data.pop("carrier_names_report", None)

        session["status"] = "complete"
        session["docx_path"] = docx_path
        session["docx_filename"] = docx_filename
        _set_session(session_id, session)

        # Return the DOCX as base64 inline so download works even if session expires
        import base64
        with open(docx_path, "rb") as df:
            docx_b64 = base64.b64encode(df.read()).decode("utf-8")

        return jsonify({
            "status": "complete",
            "filename": docx_filename,
            "download_url": f"/api/download/{session_id}",
            "docx_base64": docx_b64,
            "carrier_names": _names_report,
        })

    except Exception as e:
        logger.exception(f"Generation failed: {e}")
        session["status"] = "error"
        _set_session(session_id, session)
        return jsonify({"error": f"Document generation failed: {str(e)}"}), 500


@app.route("/api/email/<session_id>", methods=["POST"])
def client_email_draft(session_id):
    """Draft (or refine) the copy-paste client email for a generated proposal."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404
    data = session.get("extracted_data")
    if not data:
        return jsonify({"error": "No extracted data available. Run extraction first."}), 400

    payload = request.get_json(silent=True) or {}
    try:
        from client_email import build_email_context, draft_email
        import carrier_names
        # with "remove carrier names" ticked the email names no carrier either
        with carrier_names.withheld(data):
            ctx = build_email_context(data, payload.get("answers"))
            result = draft_email(
                ctx,
                instruction=payload.get("instruction"),
                previous=payload.get("previous"),
            )
        return jsonify({
            "subject": result.get("subject", ""),
            "body": result.get("body", ""),
            "missing_exclusions": result.get("missing_exclusions") or [],
            "model": result.get("model") or "",
            "models_failed": result.get("models_failed") or [],
            "context": ctx,
        })
    except Exception as e:
        logger.exception(f"Client email draft failed: {e}")
        return jsonify({"error": f"Email draft failed: {str(e)}"}), 500


@app.route("/api/download/<session_id>", methods=["GET"])
def download_doc(session_id):
    """Download the generated DOCX file."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    if not session.get("docx_path") or not os.path.exists(session.get("docx_path", "")):
        return jsonify({"error": "No document available for download"}), 404

    return send_file(
        session["docx_path"],
        as_attachment=True,
        download_name=session.get("docx_filename", "proposal.docx"),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/api/session/<session_id>", methods=["GET"])
def get_session(session_id):
    """Get session status and data."""
    session = _get_session(session_id)
    if not session:
        return jsonify({"error": "Session not found"}), 404

    return jsonify({
        "session_id": session_id,
        "client_name": session["client_name"],
        "status": session["status"],
        "files": [{"filename": f["filename"], "type": f["type"], "is_sov": f.get("is_sov", False)} for f in session["files"]],
        "has_data": session.get("extracted_data") is not None,
    })


def _build_review_summary(data):
    """Build a human-readable summary of extracted data for the review step."""
    summary = {}

    # Client info
    ci = data.get("client_info", {})
    summary["client_info"] = {
        "named_insured": ci.get("named_insured", ""),
        "dba": ci.get("dba", ""),
        "address": ci.get("address", ""),
        "entity_type": ci.get("entity_type", ""),
    }

    # Coverages found
    coverages = data.get("coverages", {})
    cov_summary = {}
    coverage_display = {
        "property": "Property",
        "excess_property": "Excess Property Layer 1",
        "excess_property_2": "Excess Property Layer 2",
        "general_liability": "General Liability",
        "umbrella": "Umbrella/Excess Layer 1",
        "umbrella_layer_2": "Excess Layer 2",
        "umbrella_layer_3": "Excess Layer 3",
        "workers_compensation": "Workers Compensation",
        "commercial_auto": "Commercial Auto",
        "crime": "Crime/Fidelity",
        "epli": "EPLI",
        "cyber": "Cyber",
        "flood": "Flood",
        "wind": "Wind / Named Storm",
        "earthquake": "Earthquake",
        "enviro_pack": "Enviro Pack",
        "terrorism": "Terrorism / TRIA",
        "equipment_breakdown": "Equipment Breakdown",
        "liquor_liability": "Liquor Liability",
        "excess_liquor_liability": "Excess Liquor Liability",
        "innkeepers_liability": "Innkeepers Liability",
        "environmental": "Environmental / Pollution",
        "workplace_violence": "Workplace Violence",
        "pollution": "Pollution Liability",
        "abuse_molestation": "Sexual Abuse & Molestation",
        "active_assailant": "Active Assailant",
        "inland_marine": "Inland Marine",
        "garage_keepers": "Garage Keepers",
        "wind_deductible_buydown": "Wind Deductible Buy Down",
        "deductible_buydown": "Deductible Buy Down",
        "property_alt_1": "Property — Policy 2",
        "property_alt_2": "Property — Policy 3",
        "property_alt_3": "Property — Policy 4",
        "property_alt_4": "Property — Policy 5",
        "liquor_liability_alt_1": "Liquor Liability — Policy 2",
        "liquor_liability_alt_2": "Liquor Liability — Policy 3",
        "general_liability_alt_1": "General Liability (Alt Quote 1)",
        "general_liability_alt_2": "General Liability (Alt Quote 2)",
        "umbrella_alt_1": "Umbrella / Excess 2",
        "umbrella_alt_2": "Umbrella / Excess 3",
        "umbrella_alt_3": "Umbrella / Excess 4",
        "workers_compensation_alt_1": "Workers Comp (Alt Quote 1)",
        "cyber_alt_1": "Cyber (Alt Quote 1)",
    }
    for key, cov in coverages.items():
        if isinstance(cov, dict) and cov.get("carrier"):
            cov_summary[key] = {
                "display_name": coverage_display.get(key, key.replace("_", " ").title()),
                "carrier": cov.get("carrier", ""),
                "premium": cov.get("premium", 0),
                "total_premium": cov.get("total_premium", 0),
                "forms_count": len(cov.get("forms_endorsements", []) or []),
                "limits_count": len(cov.get("coverage_limits", []) or []),
            }
    summary["coverages"] = cov_summary

    # Locations count
    summary["locations_count"] = len(data.get("locations", []))
    summary["named_insureds_count"] = len(data.get("named_insureds", []))

    # SOV data
    sov = data.get("sov_data", {})
    if sov:
        summary["sov"] = {
            "locations": len(sov.get("locations", [])),
            "total_tiv": sov.get("totals", {}).get("tiv", 0),
        }

    return summary


# ─── Hotel Supplemental Application (SOV to PDF) ───

_APPLICATION_FORM_HTML = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Hotel Application Builder — HUB International</title>
<style>
  body{margin:0;font-family:Arial,Helvetica,sans-serif;background:#0f1a28;color:#e8eef5;display:flex;min-height:100vh;align-items:center;justify-content:center}
  .card{background:#16202f;border:1px solid #2b3a4f;border-radius:16px;max-width:560px;width:92%;padding:34px 34px 30px}
  .brand{color:#0678d5;font-weight:700;letter-spacing:.04em;font-size:13px;text-transform:uppercase}
  h1{margin:8px 0 6px;font-size:24px;color:#fff}
  p.sub{color:#9fb0c3;font-size:14px;line-height:1.55;margin:0 0 22px}
  .drop{border:1.5px dashed #3a4a61;border-radius:12px;padding:26px;text-align:center;background:#0f1a28;margin-bottom:18px}
  .drop input{color:#cbd5e1;font-size:14px}
  .hint{color:#6b7a8d;font-size:12.5px;margin-top:8px}
  button{background:#0678d5;color:#fff;border:none;border-radius:10px;padding:13px 22px;font-size:15px;font-weight:600;cursor:pointer;width:100%}
  button:hover{background:#0a86ea}
  .note{color:#6b7a8d;font-size:12px;margin-top:16px;text-align:center}
  ul{color:#b9c6d6;font-size:13px;line-height:1.5;margin:0 0 22px;padding-left:18px}
</style></head>
<body>
  <form class="card" method="post" action="/application" enctype="multipart/form-data">
    <div class="brand">HUB International</div>
    <h1>Hotel Application Builder</h1>
    <p class="sub">Upload a hospitality SOV (.xlsx) and download a pre-filled, client-signable Hotel Supplemental Application PDF.</p>
    <ul>
      <li>Single location or a full multi-location property schedule</li>
      <li>Auto-fills business info, premises / pools / cooking / liquor detail, property values, and gross receipts</li>
      <li>Includes a representation &amp; warranty signature block</li>
    </ul>
    <div class="drop">
      <input type="file" name="sov" accept=".xlsx,.xlsm" required>
      <div class="hint">Choose your Statement of Values workbook</div>
    </div>
    <button type="submit">Generate Hotel Application PDF</button>
    <div class="note">The PDF downloads to this device. Nothing is stored on the server.</div>
  </form>
</body></html>"""


@app.route("/application", methods=["GET"])
def application_form():
    return _APPLICATION_FORM_HTML


@app.route("/application", methods=["POST"])
def application_generate():
    import tempfile
    from sov_to_application import generate as _gen_application
    f = request.files.get("sov")
    if not f or not f.filename:
        return ("Please choose an SOV .xlsx file.", 400)
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        return ("Please upload an Excel .xlsx workbook.", 400)
    tmpdir = tempfile.mkdtemp()
    in_path = os.path.join(tmpdir, "sov.xlsx")
    f.save(in_path)
    base = os.path.splitext(os.path.basename(f.filename))[0]
    out_name = base + " - Hotel Application.pdf"
    out_path = os.path.join(tmpdir, out_name)
    try:
        _gen_application(in_path, out_path)
    except Exception as e:
        import traceback
        return ("Could not generate the application: %s\n%s" % (e, traceback.format_exc()), 500)
    return send_file(out_path, as_attachment=True, download_name=out_name, mimetype="application/pdf")


# ─── ACORD 125 from Hospitality SOV (xlsx / csv) ───

_ACORD125_DIR = os.path.join(tempfile.gettempdir(), "acord125_out")
_ACORD125_TTL = 60 * 60  # generated PDFs live for one hour

_ACORD125_FORM_HTML = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>ACORD 125 Builder — HUB International</title>
<style>
  body{margin:0;font-family:Arial,Helvetica,sans-serif;background:#0f1a28;color:#e8eef5;display:flex;min-height:100vh;align-items:flex-start;justify-content:center;padding:28px 0}
  .card{background:#16202f;border:1px solid #2b3a4f;border-radius:16px;max-width:640px;width:92%;padding:34px 34px 30px}
  .brand{color:#0678d5;font-weight:700;letter-spacing:.04em;font-size:13px;text-transform:uppercase}
  h1{margin:8px 0 6px;font-size:24px;color:#fff}
  p.sub{color:#9fb0c3;font-size:14px;line-height:1.55;margin:0 0 18px}
  ul.pts{color:#b9c6d6;font-size:13px;line-height:1.5;margin:0 0 20px;padding-left:18px}
  .drop{border:1.5px dashed #3a4a61;border-radius:12px;padding:26px;text-align:center;background:#0f1a28;margin-bottom:14px;cursor:pointer;transition:border-color .15s,background .15s}
  .drop.over{border-color:#0678d5;background:#12233a}
  .drop input{display:none}
  .drop .big{font-size:15px;color:#e8eef5;font-weight:600}
  .drop .hint{color:#6b7a8d;font-size:12.5px;margin-top:8px}
  .drop .file{color:#7dd3fc;font-size:13px;margin-top:10px;word-break:break-all}
  label.lbl{display:block;color:#9fb0c3;font-size:12.5px;margin:12px 0 5px}
  input.txt{width:100%;box-sizing:border-box;background:#0f1a28;border:1px solid #2b3a4f;border-radius:9px;color:#e8eef5;padding:11px 12px;font-size:14px}
  input.txt:focus{outline:none;border-color:#0678d5}
  button{background:#0678d5;color:#fff;border:none;border-radius:10px;padding:13px 22px;font-size:15px;font-weight:600;cursor:pointer;width:100%;margin-top:16px}
  button:hover{background:#0a86ea}
  button:disabled{background:#2b3a4f;color:#7f8ea1;cursor:default}
  .note{color:#6b7a8d;font-size:12px;margin-top:14px;text-align:center}
  #out{display:none;margin-top:22px;border-top:1px solid #2b3a4f;padding-top:18px}
  .stat{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin:0 0 14px}
  .stat div{background:#0f1a28;border:1px solid #2b3a4f;border-radius:10px;padding:10px 8px;text-align:center}
  .stat b{display:block;font-size:17px;color:#fff}
  .stat span{font-size:11px;color:#7f8ea1;text-transform:uppercase;letter-spacing:.04em}
  h3{margin:14px 0 6px;font-size:13px;color:#9fb0c3;text-transform:uppercase;letter-spacing:.05em}
  ul.rep{margin:0;padding-left:18px;font-size:13px;line-height:1.5;color:#cbd5e1}
  ul.rep.fix li{color:#f3b921}
  ul.rep.warn li{color:#fca5a5}
  a.dl{display:block;text-align:center;background:#3ebd3e;color:#fff;border-radius:10px;padding:13px 22px;font-size:15px;font-weight:600;text-decoration:none;margin-top:16px}
  a.dl:hover{background:#34a834}
  .err{display:none;background:#3b1a22;border:1px solid #ac1534;color:#fecaca;border-radius:10px;padding:12px 14px;font-size:13px;margin-top:14px;white-space:pre-wrap}
  .ni{color:#e8eef5;font-size:14px;margin:4px 0 0}
</style></head>
<body>
  <div class="card">
    <div class="brand">HUB International</div>
    <h1>ACORD Forms Builder</h1>
    <p class="sub">Drop a hospitality SOV (.xlsx or .csv) and get completed, still-editable ACORD applications: the 125 commercial application plus the 126 (general liability), 140 (property) and 130 (workers compensation) sections, each with continuation schedules for every location.</p>
    <ul class="pts">
      <li>First Named Insured = the corporate/parent entity (the SOV Client Name when the hotels sit in separate LLCs); every location entity is listed on the forms</li>
      <li>125: the premises page repeats so every location appears; 140: one premises page per building; 126 and 130: hazards, locations and class codes on continuation schedules</li>
      <li>Producer block, lines of business, limits, attachments, prior carriers and remarks are filled from the SOV; what the SOV cannot answer is reported below and left blank on the form</li>
    </ul>
    <div class="drop" id="drop">
      <input type="file" id="sov" accept=".xlsx,.xlsm,.csv">
      <div class="big">Drop the SOV here or click to choose</div>
      <div class="hint">Excel (.xlsx) or CSV — HUB pipeline layout, one row per location</div>
      <div class="file" id="fname"></div>
    </div>
    <label class="lbl">Forms to generate</label>
    <div class="forms">
      <label><input type="checkbox" class="frm" value="125" checked> ACORD 125 <span>Commercial application</span></label>
      <label><input type="checkbox" class="frm" value="126" checked> ACORD 126 <span>General liability</span></label>
      <label><input type="checkbox" class="frm" value="140" checked> ACORD 140 <span>Property</span></label>
      <label><input type="checkbox" class="frm" value="130" checked> ACORD 130 <span>Workers compensation</span></label>
    </div>
    <label class="lbl" for="ni1">First Named Insured (corporate / parent entity) — optional, overrides what the SOV says</label>
    <input class="txt" id="ni1" type="text" placeholder="e.g. Murphco of Florida Inc" autocomplete="off">
    <button id="go" disabled>Generate ACORD forms</button>
    <div class="err" id="err"></div>
    <div id="out">
      <div class="stat">
        <div><b id="s-loc">-</b><span>Locations</span></div>
        <div><b id="s-rooms">-</b><span>Rooms</span></div>
        <div><b id="s-tiv">-</b><span>TIV</span></div>
        <div><b id="s-pages">-</b><span>Pages</span></div>
      </div>
      <h3>Named insureds</h3><p class="ni" id="r-ni"></p>
      <div id="files"></div>
      <a class="dl" id="dlzip" href="#" style="display:none">Download all (zip)</a>
    </div>
    <div class="note">Nothing is stored — generated files are discarded after one hour.</div>
  </div>
<style>
  .forms{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:0 0 4px}
  .forms label{display:flex;align-items:center;gap:8px;background:#0f1a28;border:1px solid #2b3a4f;border-radius:9px;padding:10px 12px;font-size:13.5px;color:#e8eef5;cursor:pointer}
  .forms label span{color:#7f8ea1;font-size:12px}
  .forms input{accent-color:#0678d5;width:15px;height:15px}
  .frow{border:1px solid #2b3a4f;border-radius:12px;padding:14px 16px;margin:12px 0;background:#0f1a28}
  .frow h4{margin:0 0 4px;font-size:14px;color:#fff}
  .frow .meta{color:#9fb0c3;font-size:12.5px;margin-bottom:6px}
  .frow details{margin-top:6px}
  .frow summary{cursor:pointer;color:#9fb0c3;font-size:12.5px}
  .frow a.dl{margin-top:10px;padding:10px 16px;font-size:14px}
  .frow .fail{color:#fca5a5;font-size:13px;white-space:pre-wrap}
</style>
<script>
(function(){
  var drop=document.getElementById('drop'), inp=document.getElementById('sov'), go=document.getElementById('go'),
      fname=document.getElementById('fname'), err=document.getElementById('err'), out=document.getElementById('out');
  var file=null;
  var LABEL={'125':'ACORD 125 - Commercial Insurance Application','126':'ACORD 126 - Commercial General Liability Section','140':'ACORD 140 - Property Section','130':'ACORD 130 - Workers Compensation Application'};
  function setFile(f){
    if(!f) return;
    if(!/\\.(xlsx|xlsm|csv)$/i.test(f.name)){ err.style.display='block'; err.textContent='Please choose an .xlsx or .csv SOV.'; return; }
    file=f; fname.textContent=f.name; err.style.display='none'; go.disabled=false;
  }
  drop.addEventListener('click',function(){ inp.click(); });
  inp.addEventListener('change',function(){ setFile(inp.files[0]); });
  ['dragenter','dragover'].forEach(function(ev){ drop.addEventListener(ev,function(e){ e.preventDefault(); drop.classList.add('over'); }); });
  ['dragleave','drop'].forEach(function(ev){ drop.addEventListener(ev,function(e){ e.preventDefault(); drop.classList.remove('over'); }); });
  drop.addEventListener('drop',function(e){ if(e.dataTransfer.files&&e.dataTransfer.files[0]) setFile(e.dataTransfer.files[0]); });
  function money(n){ return '$'+Number(n||0).toLocaleString('en-US'); }
  function selectedForms(){ return Array.prototype.slice.call(document.querySelectorAll('.frm')).filter(function(c){ return c.checked; }).map(function(c){ return c.value; }); }
  function list(title, items, cls){
    if(!items||!items.length) return '';
    var h=(title?'<h3>'+title+'</h3>':'')+'<ul class="rep'+(cls?' '+cls:'')+'">';
    items.forEach(function(t){ h+='<li>'+String(t).replace(/&/g,'&amp;').replace(/</g,'&lt;')+'</li>'; });
    return h+'</ul>';
  }
  function esc(s){ return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;'); }
  go.addEventListener('click',function(){
    if(!file) return;
    var forms=selectedForms();
    if(!forms.length){ err.style.display='block'; err.textContent='Tick at least one form.'; return; }
    go.disabled=true; go.textContent='Generating…'; err.style.display='none'; out.style.display='none';
    var fd=new FormData(); fd.append('sov',file); fd.append('first_named_insured',document.getElementById('ni1').value||''); fd.append('forms',forms.join(','));
    fetch('/acord125/generate',{method:'POST',body:fd}).then(function(r){ return r.text().then(function(t){ return {ok:r.ok,text:t}; }); })
    .then(function(res){
      go.disabled=false; go.textContent='Generate ACORD forms';
      if(!res.ok){ err.style.display='block'; err.textContent=res.text; return; }
      var j=JSON.parse(res.text), files=j.files||[], first=null, pages=0;
      files.forEach(function(f){ if(f.report){ pages+=f.report.pages||0; if(!first) first=f.report; } });
      var r=first||j.report||{};
      document.getElementById('s-loc').textContent=r.locations!=null?r.locations:'-';
      document.getElementById('s-rooms').textContent=r.rooms!=null?Number(r.rooms).toLocaleString('en-US'):'-';
      document.getElementById('s-tiv').textContent=r.tiv!=null?money(r.tiv):'-';
      document.getElementById('s-pages').textContent=pages||'-';
      document.getElementById('r-ni').textContent=(r.named_insureds||[]).join('  |  ')+(r.fni_source?'   ('+r.fni_source+')':'')+'   —   effective '+(r.effective||'')+' to '+(r.expiration||'')+'   —   '+(r.lines||'');
      var host=document.getElementById('files'); host.innerHTML='';
      files.forEach(function(f){
        var div=document.createElement('div'); div.className='frow';
        var h='<h4>'+esc(LABEL[f.form]||('ACORD '+f.form))+'</h4>';
        if(f.error){ h+='<div class="fail">'+esc(f.error)+'</div>'; div.innerHTML=h; host.appendChild(div); return; }
        var rp=f.report||{}, meta=[];
        if(rp.pages) meta.push(rp.pages+' pages');
        if(rp.locations!=null) meta.push(rp.locations+' locations');
        if(rp.premises!=null) meta.push(rp.premises+' premises pages');
        if(rp.hazards!=null) meta.push(rp.hazards+' hazard rows');
        if(rp.class_rows!=null) meta.push(rp.class_rows+' class rows');
        if(rp.edition==='FL') meta.push('FL edition');
        h+='<div class="meta">'+esc(meta.join('  ·  '))+'</div>';
        h+=list('Data corrections',rp.corrections,'fix')+list('Warnings',rp.warnings,'warn');
        h+='<details><summary>Left blank — for the client to complete ('+((rp.blanks||[]).length)+')</summary>'+list('',rp.blanks)+'</details>';
        h+='<a class="dl" href="/acord125/download/'+j.token+'/'+f.form+'">Download '+esc(f.out_name)+'</a>';
        div.innerHTML=h; host.appendChild(div);
      });
      var z=document.getElementById('dlzip');
      if(j.zip_name){ z.href='/acord125/download/'+j.token+'/zip'; z.textContent='Download all - '+j.zip_name; z.style.display='block'; } else { z.style.display='none'; }
      out.style.display='block'; out.scrollIntoView({behavior:'smooth',block:'start'});
    }).catch(function(e){ go.disabled=false; go.textContent='Generate ACORD forms'; err.style.display='block'; err.textContent='Request failed: '+e; });
  });
})();
</script>
</body></html>"""


def _acord125_sweep():
    """Drop generated PDFs older than the TTL."""
    import time
    try:
        now = time.time()
        for n in os.listdir(_ACORD125_DIR):
            p = os.path.join(_ACORD125_DIR, n)
            if os.path.isfile(p) and now - os.path.getmtime(p) > _ACORD125_TTL:
                os.remove(p)
    except Exception:
        pass


@app.route("/acord125", methods=["GET"])
def acord125_form():
    return _ACORD125_FORM_HTML


_ACORD_FORMS = ("125", "126", "140", "130")


@app.route("/acord125/generate", methods=["POST"])
def acord125_generate():
    """Generate the ticked ACORD forms (125 by default) from one SOV. Returns
    {token, files: [{form, out_name, report | error}], zip_name, out_name, report}
    where out_name / report describe the first form (kept for older callers)."""
    import json as _json
    import zipfile
    from acord_forms_from_sov import generate_form as _gen_form, load as _load_ctx
    f = request.files.get("sov")
    if not f or not f.filename:
        return ("Please choose an SOV .xlsx or .csv file.", 400)
    ext = os.path.splitext(f.filename)[1].lower()
    if ext not in (".xlsx", ".xlsm", ".csv"):
        return ("Please upload an Excel .xlsx workbook or a .csv export of the SOV.", 400)
    forms = [x.strip() for x in (request.form.get("forms") or "125").split(",") if x.strip() in _ACORD_FORMS]
    if not forms:
        return ("Tick at least one ACORD form (125, 126, 130, 140).", 400)
    forms = [x for x in _ACORD_FORMS if x in forms]
    os.makedirs(_ACORD125_DIR, exist_ok=True)
    _acord125_sweep()
    token = uuid.uuid4().hex
    in_path = os.path.join(_ACORD125_DIR, token + "_in" + ext)
    f.save(in_path)
    fni = request.form.get("first_named_insured", "")
    files, ctx = [], None
    try:
        for form in forms:
            out_path = os.path.join(_ACORD125_DIR, "%s_%s.pdf" % (token, form))
            try:
                if form != "125" and ctx is None:
                    ctx = _load_ctx(in_path, first_named_insured=fni)
                info = _gen_form(form, in_path, out_path, first_named_insured=fni, ctx=ctx)
                files.append({"form": form, "out_name": info["out_name"], "report": info})
            except Exception as e:
                import traceback
                logger.error("ACORD %s generation failed: %s\n%s", form, e, traceback.format_exc())
                files.append({"form": form, "error": "Could not generate the ACORD %s: %s" % (form, e)})
    finally:
        try:
            os.remove(in_path)
        except Exception:
            pass
    ok = [x for x in files if "out_name" in x]
    if not ok:
        return (files[0].get("error") or "Could not generate the ACORD forms.", 500)
    zip_name = ""
    if len(ok) > 1:
        base = ok[0]["out_name"].split(" - ", 1)[1].rsplit(".pdf", 1)[0] if " - " in ok[0]["out_name"] else "forms"
        zip_name = "ACORD forms - %s.zip" % base
        with zipfile.ZipFile(os.path.join(_ACORD125_DIR, token + ".zip"), "w", zipfile.ZIP_DEFLATED) as z:
            for x in ok:
                z.write(os.path.join(_ACORD125_DIR, "%s_%s.pdf" % (token, x["form"])), x["out_name"])
    meta = {"zip_name": zip_name, "files": {x["form"]: x["out_name"] for x in ok}}
    with open(os.path.join(_ACORD125_DIR, token + ".json"), "w") as fh:
        _json.dump(meta, fh)
    first = ok[0]
    return jsonify({"token": token, "files": files, "zip_name": zip_name, "forms": [x["form"] for x in ok],
                    "out_name": first["out_name"], "report": first["report"]})


def _acord_meta(token):
    import json as _json
    try:
        with open(os.path.join(_ACORD125_DIR, token + ".json")) as fh:
            return _json.load(fh)
    except Exception:
        return {"zip_name": "", "files": {}}


@app.route("/acord125/download/<token>", methods=["GET"])
@app.route("/acord125/download/<token>/<form>", methods=["GET"])
def acord125_download(token, form=None):
    if not token.isalnum() or (form and form not in _ACORD_FORMS + ("zip",)):
        return ("Not found", 404)
    meta = _acord_meta(token)
    if form == "zip":
        path = os.path.join(_ACORD125_DIR, token + ".zip")
        if not os.path.exists(path):
            return ("That download has expired - generate the forms again.", 404)
        return send_file(path, as_attachment=True, download_name=meta.get("zip_name") or "ACORD forms.zip", mimetype="application/zip")
    if not form:  # older single-form links
        form = next((x for x in _ACORD_FORMS if x in meta.get("files", {})), "125")
    pdf = os.path.join(_ACORD125_DIR, "%s_%s.pdf" % (token, form))
    if not os.path.exists(pdf):
        return ("That download has expired - generate the ACORD %s again." % form, 404)
    name = meta.get("files", {}).get(form) or ("ACORD %s.pdf" % form)
    return send_file(pdf, as_attachment=True, download_name=name, mimetype="application/pdf")


# ─── Main ───

if __name__ == "__main__":
    port = int(os.environ.get("WEB_PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
