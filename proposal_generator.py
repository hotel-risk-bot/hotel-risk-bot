#!/usr/bin/env python3
"""
Hotel Insurance Proposal - DOCX Generator
Generates complete branded DOCX proposals following HUB International design system.
23-section document with full compliance pages.
"""

import os
import logging
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import datetime
import re

import carrier_names

# Constants and lookup tables extracted to separate module
from proposal_constants import (
    ELECTRIC_BLUE, CLASSIC_BLUE, ARCTIC_GRAY, EGGSHELL, WHITE, CHARCOAL,
    ELECTRIC_BLUE_HEX, CLASSIC_BLUE_HEX, ARCTIC_GRAY_HEX, EGGSHELL_HEX,
    LOGO_PATH, AM_BEST_RATINGS,
)

logger = logging.getLogger(__name__)



# Module-level state normalization for use across all generator functions
_STATE_ABBREVS = {
    "ALABAMA": "AL", "ALASKA": "AK", "ARIZONA": "AZ", "ARKANSAS": "AR",
    "CALIFORNIA": "CA", "COLORADO": "CO", "CONNECTICUT": "CT", "DELAWARE": "DE",
    "FLORIDA": "FL", "GEORGIA": "GA", "HAWAII": "HI", "IDAHO": "ID",
    "ILLINOIS": "IL", "INDIANA": "IN", "IOWA": "IA", "KANSAS": "KS",
    "KENTUCKY": "KY", "LOUISIANA": "LA", "MAINE": "ME", "MARYLAND": "MD",
    "MASSACHUSETTS": "MA", "MICHIGAN": "MI", "MINNESOTA": "MN", "MISSISSIPPI": "MS",
    "MISSOURI": "MO", "MONTANA": "MT", "NEBRASKA": "NE", "NEVADA": "NV",
    "NEW HAMPSHIRE": "NH", "NEW JERSEY": "NJ", "NEW MEXICO": "NM", "NEW YORK": "NY",
    "NORTH CAROLINA": "NC", "NORTH DAKOTA": "ND", "OHIO": "OH", "OKLAHOMA": "OK",
    "OREGON": "OR", "PENNSYLVANIA": "PA", "RHODE ISLAND": "RI", "SOUTH CAROLINA": "SC",
    "SOUTH DAKOTA": "SD", "TENNESSEE": "TN", "TEXAS": "TX", "UTAH": "UT",
    "VERMONT": "VT", "VIRGINIA": "VA", "WASHINGTON": "WA", "WEST VIRGINIA": "WV",
    "WISCONSIN": "WI", "WYOMING": "WY", "DISTRICT OF COLUMBIA": "DC",
}

def _normalize_state(s):
    """Normalize state name/abbreviation to 2-letter code."""
    s = str(s or "").strip().upper()
    return _STATE_ABBREVS.get(s, s)

def _clean_carrier_name(name):
    """Strip (Non-Adm), (Non-Admitted), (Surplus Lines) etc. from carrier names."""
    if not name:
        return name
    import re
    name = re.sub(r'\s*\(Non-Adm(?:itted)?\)', '', name, flags=re.IGNORECASE).strip()
    name = re.sub(r'\s*\(Surplus Lines?\)', '', name, flags=re.IGNORECASE).strip()
    name = re.sub(r'\s*\(E&S\)', '', name, flags=re.IGNORECASE).strip()
    return name


def _short_carrier_label(carrier):
    """Condense a full carrier name for use inside a table/section header.
    Keeps the first brand word(s) and strips suffixes like 'Insurance Company',
    'Specialty', 'Underwriters', 'Surplus Lines', legal suffixes, etc."""
    if not carrier or carrier_names.active():
        return ""                 # no carrier names on this proposal: the quote is "Option N"
    import re
    c = _clean_carrier_name(str(carrier))
    # Drop trailing legal/structural terms — keep the recognizable brand.
    c = re.sub(r'\s*\bInsurance Company\b', '', c, flags=re.IGNORECASE)
    c = re.sub(r'\s*\bInsurance Co\.?\b', '', c, flags=re.IGNORECASE)
    c = re.sub(r'\s*\bSpecialty Underwriters?\b', ' Specialty', c, flags=re.IGNORECASE)
    c = re.sub(r'\s*\bIndemnity Company\b', '', c, flags=re.IGNORECASE)
    c = re.sub(r'\s*\bCompany\b', '', c, flags=re.IGNORECASE)
    c = re.sub(r'\s*\bIns\.?\b', '', c, flags=re.IGNORECASE)
    c = re.sub(r'\s*,?\s*(LLC|Ltd|Inc|Corp|LLP|PLC|SE)\.?\b', '', c, flags=re.IGNORECASE)
    c = re.sub(r'\s{2,}', ' ', c).strip(' ,')
    return c


def _gl_alt_label(coverages, alt_key, fallback_option_number):
    """Return the friendly label for a secondary GL coverage key.

    A secondary GL quote may be either:
      (a) a competing alternative for the same risk — legitimate 'Option 2'
          language applies, OR
      (b) a split-panel placement where two GL carriers each cover a DIFFERENT
          subset of locations.

    We can't always know which from extracted data alone, but in both cases the
    most informative label for the broker/client is the CARRIER NAME. That
    avoids the prior bug where a split panel was misrepresented as 'Option 2'.

    Returns strings suitable for inline use like "General Liability (Travelers)"
    or — if carrier is unknown — the legacy 'Option N' fallback.
    """
    return _alt_label(coverages, alt_key, "General Liability", fallback_option_number)


def _gl_alt_section_title(coverages, alt_key, fallback_option_number):
    """Section-header variant of _gl_alt_label — longer prefix ('Coverage')."""
    return _alt_section_title(coverages, alt_key, "General Liability", fallback_option_number)


def _alt_label(coverages, alt_key, line_name, fallback_option_number):
    """'Property (Canopius US)' / 'General Liability (Travelers)' for a second policy or quote
    of a line, named by its carrier; 'Option N' only when the carrier is unknown. Property gets
    the same treatment as GL since Nov 16 2026 (WS Management: a separate Canopius policy for
    one hotel beside the HotelBound master read as 'Property (Option 2)')."""
    cov = coverages.get(alt_key) if isinstance(coverages, dict) else None
    carrier = _short_carrier_label(cov.get("carrier", "") if isinstance(cov, dict) else "")
    if not carrier:
        return f"{line_name} (Option {fallback_option_number})"
    return f"{line_name} ({carrier})"


def _alt_section_title(coverages, alt_key, line_name, fallback_option_number):
    """Section-header variant of _alt_label: 'Property Coverage — Canopius US'."""
    cov = coverages.get(alt_key) if isinstance(coverages, dict) else None
    carrier = _short_carrier_label(cov.get("carrier", "") if isinstance(cov, dict) else "")
    if not carrier:
        return f"{line_name} Coverage — Option {fallback_option_number}"
    return f"{line_name} Coverage — {carrier}"


# ── Every quote that was read gets its place (HOS Management, Dec 19 2026) ───────────────────
# The extractor stores a 2nd, 3rd ... quote of a line as <line>_alt_1 .. <line>_alt_4. The pages
# below walked fixed name lists that knew property and GL up to _alt_2 and no second liquor,
# crime, auto ... quote at all. HOS Management had four property quotes and two liquor quotes:
# Lexington ($33,760.00, property_alt_3) and the second Mount Vernon liquor policy ($7,804.24,
# liquor_liability_alt_1) were read, then left off the Premium Summary and its total
# ($41,564.24 short), the Subjectivities page and the Carrier Ratings table, and the Lexington
# section printed after Liquor as "Property Coverage — Option 4".
_ALT_KEY_RE = re.compile(r"^(?P<base>[a-z][a-z0-9_]*?)_alt_(?P<n>\d+)$")
_PROPERTY_ALT_MAX = 4          # the extractor fills <line>_alt_1 .. _alt_4
# Alternates the Premium Summary lists by number, not by carrier; their headings stay 'Option N'.
_NUMBERED_ALT_KEYS = ("workers_compensation_alt_1", "cyber_alt_1")


def _alt_parts(key):
    """('property', 3) for 'property_alt_3'; (None, 0) for a key that is not an extra quote."""
    m = _ALT_KEY_RE.match(str(key or ""))
    return (m.group("base"), int(m.group("n"))) if m else (None, 0)


def _is_property_policy_key(key):
    """The main property policy or any further property quote (property_alt_N)."""
    return key == "property" or _alt_parts(key)[0] == "property"


def _has_premium(cov):
    if not isinstance(cov, dict):
        return False
    for f in ("total_premium", "premium"):
        v = cov.get(f)
        try:
            if (_parse_currency(v) if isinstance(v, str) else float(v or 0)) > 0:
                return True
        except (TypeError, ValueError):
            continue
    return False


def _pretty_line(key):
    return str(key or "").replace("_", " ").strip().title()


def _unlisted_quotes(coverages, known):
    """Extra quotes of a line (<line>_alt_N with a carrier or a premium) that `known` does not
    name. A line the lists do not know at all is left alone: it has no section either, and a
    stray entry (a package total beside its parts) must not be added to the account total."""
    out = []
    for key, cov in (coverages or {}).items():
        if key in known or not isinstance(cov, dict):
            continue
        base, _n = _alt_parts(key)
        if base and (str(cov.get("carrier") or "").strip() or _has_premium(cov)):
            out.append(key)
    return out


def _name_every_quote(coverages, coverage_names):
    """coverage_names plus a row for every quote in `coverages` that it does not list, so a page
    that walks this list cannot leave out an extra quote that was read. It goes straight after
    its line's last listed row and is named by its carrier like the listed ones ('Property
    (Lexington)'; 'Option N' when the carrier is unknown). The list itself is returned when
    nothing is missing, so a proposal without extra quotes prints exactly as before."""
    coverages = coverages if isinstance(coverages, dict) else {}
    missing = _unlisted_quotes(coverages, coverage_names)
    if not missing:
        return coverage_names
    by_base = {}
    for key in missing:
        base, n = _alt_parts(key)
        if base == "umbrella":
            label = f"Umbrella / Excess {n + 1}"
        else:
            line = coverage_names.get(base) or _pretty_line(base)
            label = _alt_label(coverages, key, line, n + 1)
        by_base.setdefault(base, []).append((n, key, label))
    listed = list(coverage_names.keys())

    def _family(k):
        return _alt_parts(k)[0] or k

    out = {}
    for i, k in enumerate(listed):
        out[k] = coverage_names[k]
        fam = _family(k)
        if fam in by_base and not any(_family(k2) == fam for k2 in listed[i + 1:]):
            for _n, ak, label in sorted(by_base.pop(fam)):
                out[ak] = label
    for fam in sorted(by_base):                       # extra quotes of a line the list does not name
        for _n, ak, label in sorted(by_base[fam]):
            out[ak] = label
    return out


def _lines_written_by(data, carrier_name):
    """'General Liability, Liquor Liability' for the lines of coverage a carrier writes on this
    proposal; "" when none matches. Names a payment terms row when carrier names are left off
    and the quote gave no policy type."""
    want = _clean_carrier_name(str(carrier_name or "")).strip().lower()
    if not want:
        return ""
    names = []
    for key, cov in ((data.get("coverages") or {}) if isinstance(data, dict) else {}).items():
        if not isinstance(cov, dict):
            continue
        have = _clean_carrier_name(str(cov.get("carrier") or "")).strip().lower()
        if have and (have == want or have in want or want in have):
            base, _n = _alt_parts(key)
            label = {"umbrella": "Umbrella / Excess", "epli": "EPLI", "workers_comp": "Workers Compensation",
                     "umbrella_layer_2": "2nd Excess Layer", "umbrella_layer_3": "3rd Excess Layer",
                     "umbrella_layer_4": "4th Excess Layer"}.get(base or key) or _pretty_line(base or key)
            if label not in names:
                names.append(label)
    return ", ".join(names)


def lookup_am_best(carrier_name):
    """Look up AM Best rating for a carrier. Returns rating or None."""
    if not carrier_name:
        return None
    name_lower = carrier_name.lower().strip()
    # Direct match
    if name_lower in AM_BEST_RATINGS:
        return AM_BEST_RATINGS[name_lower]
    # Partial match - check if any key is contained in the carrier name
    for key, rating in AM_BEST_RATINGS.items():
        if key in name_lower or name_lower in key:
            return rating
    return None

# Default Service Team
SERVICE_TEAM = [
    {
        "role": "Hotel Franchise Practice Leader",
        "name": "Stefan Burkey",
        "phone": "O: 407-636-8133\nM: 407-782-1900",
        "email": "stefan.burkey@hubinternational.com"
    },
    {
        "role": "Account Executive",
        "name": "Maureen Harvey, CIC, CRM",
        "phone": "O: 407-893-3830\nF: 407-831-3063",
        "email": "maureen.harvey@hubinternational.com"
    },
    {
        "role": "Senior Franchise Claims Advocate",
        "name": "Sheena Callazo, RPLU",
        "phone": "O: 630-468-5674",
        "email": "sheena.callazo@hubinternational.com"
    }
]

# Fixed Service Team members (always shown).
SERVICE_TEAM_LEADER = {
    "role": "Hotel Franchise Practice Leader",
    "name": "Stefan Burkey",
    "phone": "O: 407-636-8133\nM: 407-782-1900",
    "email": "stefan.burkey@hubinternational.com",
}
SERVICE_TEAM_CLAIMS_ADVOCATE = {
    "role": "Senior Franchise Claims Advocate",
    "name": "Sheena Callazo, RPLU",
    "phone": "O: 630-468-5674",
    "email": "sheena.callazo@hubinternational.com",
}
# Selectable in the web UI before generating.
ACCOUNT_EXECUTIVES = {
    "maureen_harvey": {"role": "Account Executive", "name": "Maureen Harvey, CIC, CRM",
        "phone": "O: 407-893-3830\nF: 407-831-3063", "email": "maureen.harvey@hubinternational.com"},
    # Added Nov 20 2026 (Stefan). The address is as HUB issued it: "millerstewar", cut at 20 characters.
    "monique_miller_stewart": {"role": "Hotel Franchise Team Lead and Account Executive",
        "name": "Monique Miller-Stewart",
        "phone": "O: 312-279-4865", "email": "monique.millerstewar@hubinternational.com"},
    "natalie_clements": {"role": "Account Manager - Hotel Franchise", "name": "Natalie Clements",
        "phone": "O: 312-429-2310", "email": "natalie.clements@hubinternational.com"},
    # Dec 22 2026 (Stefan): Julie Light added, Becca Hanes removed. No phone number given yet.
    "julie_light": {"role": "Account Manager - Hotel Franchise", "name": "Julie Light",
        "phone": "", "email": "julie.light@hubinternational.com"},
    "hayley_cohrs": {"role": "Account Manager - Hotel Franchise", "name": "Hayley Cohrs",
        "phone": "O: 312-429-2262\nM: 312-343-8186", "email": "hayley.cohrs@hubinternational.com"},
    "katherine_koska": {"role": "Account Manager - Hotel Franchise", "name": "Katherine Koska, CLCS",
        "phone": "M: 630-877-3217", "email": "katherine.koska@hubinternational.com"},
}
ASSOCIATE_ACCOUNT_MANAGERS = {
    "liam_omahoney": {"role": "Associate Account Manager", "name": "Liam O'Mahoney",
        "phone": "O: 312-596-7542", "email": "liam.omahony@hubinternational.com"},
    "nick_siozios": {"role": "Associate Account Manager", "name": "Nick Siozios",
        "phone": "O: 630-468-5673", "email": "nick.siozios@hubinternational.com"},
}

def _build_service_team(data):
    """Assemble Service Team rows from web-UI selections. Leader (Stefan) and Claims
    Advocate (Sheena) are always included; Account Executive is selectable and an
    Associate Account Manager is optional."""
    st = (data.get("service_team") or {}) if isinstance(data, dict) else {}
    ae_id = (st.get("account_executive") or "maureen_harvey").strip()
    ae = ACCOUNT_EXECUTIVES.get(ae_id, ACCOUNT_EXECUTIVES["maureen_harvey"])
    team = [SERVICE_TEAM_LEADER, ae]
    assoc = ASSOCIATE_ACCOUNT_MANAGERS.get((st.get("associate_account_manager") or "").strip())
    if assoc:
        team.append(assoc)
    team.append(SERVICE_TEAM_CLAIMS_ADVOCATE)
    return team

OFFICE_LOCATIONS = [
    "HUB International Midwest Limited — 203 N LaSalle, Suite 2000, Chicago, IL 60601",
]

# California Licenses
CA_LICENSES = [
    ("Agency Two Insurance Marketing Group, LLC, d/b/a AgencyOne", "0H44808"),
    ("All World Insurance Services, Inc.", "0F69702"),
    ("Avant Brokerage LLC", "0I77138"),
    ("Avant Specialty Claims, LLC", "6003211"),
    ("Avant Underwriters, LLC", "0G67877"),
    ("Brokers' Service Marketing Group II LLC", "0E02001"),
    ("Business Underwriters Associates Agency Inc.", "0C26183"),
    ("Chun-Ha Insurance Services, Inc.", "0F71901"),
    ("Dale Barton Agency", "0137389"),
    ("FNA Insurance Services Inc", "0I72746"),
    ("HUB Heartland, LLC", "0H15020"),
    ("HUB International Insurance Services Inc.", "0757776"),
    ("HUB International Iowa, LLC", "0K02887"),
    ("HUB International Mid-Atlantic Inc.", "0D58520"),
    ("HUB International Midwest Limited (MWW)", "0D08495"),
    ("HUB International Mountain States Limited", "0A96371"),
    ("HUB International New England, LLC", "0F79381"),
    ("HUB International Northeast Limited", "0E16962"),
    ("HUB International Northwest LLC", "0D08450"),
    ("HUB International Texas, Inc.", "0E24644"),
    ("HUB International Transportation Insurance Services Inc", "0D43442"),
    ("ISR Marine Insurance Services LLC", "0I67807"),
    ("Program Brokerage Corporation", "0B27851"),
    ("Sadler & Company, Inc.", "0B57651"),
    ("SBR Services, LLC", "6007384"),
    ("Silverstone Group, LLC", "0D79635"),
    ("Specialty Program Group LLC", "0L09546"),
    ("Squaremouth LLC", "0H58357"),
    ("The HDH Group, Inc.", "0C66771"),
    ("VIU by HUB", "6010202"),
]


# ─── Helper Functions ─────────────────────────────────────────

def set_cell_shading(cell, color_hex):
    """Set cell background color. Replaces any existing <w:shd> — appending a second
    one is schema-invalid and Word keeps the FIRST, which meant the yellow
    high-risk-exclusion highlight silently lost to the alternating-row gray on
    every even row (found Sep 15 2026)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}" w:val="clear"/>')
    tcPr.append(shading)


def set_cell_border(cell, **kwargs):
    """Set cell borders. kwargs: top, bottom, left, right with values like '1pt'."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}></w:tcBorders>')
    for edge, val in kwargs.items():
        element = parse_xml(
            f'<w:{edge} {nsdecls("w")} w:val="single" w:sz="4" w:space="0" w:color="{ARCTIC_GRAY_HEX}"/>'
        )
        tcBorders.append(element)
    tcPr.append(tcBorders)


def remove_cell_borders(cell):
    """Remove all borders from a cell."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="none" w:sz="0" w:space="0"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)


def set_cell_width(cell, inches):
    """Set cell width in inches using XML."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(inches * 1440)}" w:type="dxa"/>')
    existing = tcPr.find(qn('w:tcW'))
    if existing is not None:
        tcPr.remove(existing)
    tcPr.append(tcW)


def set_cell_vertical_alignment(cell, align="center"):
    """Set vertical alignment of cell content."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    vAlign = parse_xml(f'<w:vAlign {nsdecls("w")} w:val="{align}"/>')
    existing = tcPr.find(qn('w:vAlign'))
    if existing is not None:
        tcPr.remove(existing)
    tcPr.append(vAlign)


def add_formatted_paragraph(doc, text, size=11, color=CLASSIC_BLUE, bold=False,
                            italic=False, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                            space_before=0, space_after=0):
    """Add a formatted paragraph to the document."""
    p = doc.add_paragraph()
    p.alignment = alignment
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = Pt(14)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = "Calibri"
    return p


def add_section_header(doc, text):
    """Add a 22pt Classic Blue bold section header with enough space to clear page header."""
    return add_formatted_paragraph(doc, text, size=22, color=CLASSIC_BLUE, bold=True,
                                   space_before=36, space_after=12)


def add_subsection_header(doc, text):
    """Add a 14pt Electric Blue bold subsection header."""
    return add_formatted_paragraph(doc, text, size=14, color=ELECTRIC_BLUE, bold=True,
                                   space_before=12, space_after=8)


def create_styled_table(doc, headers, rows, col_widths=None, header_size=10, body_size=10,
                        total_width=7.5, col_alignments=None, header_alignments=None):
    """Create a table with HUB styling: Electric Blue header, alternating rows.
    
    Args:
        doc: Document object
        headers: List of header strings
        rows: List of row data lists
        col_widths: List of column widths in inches. If None, auto-calculated.
        header_size: Font size for header row (default 10pt)
        body_size: Font size for body rows (default 10pt)
        total_width: Total table width in inches (default 7.5)
        col_alignments: Dict or list of WD_ALIGN_PARAGRAPH values per column for body rows. If None, all left-aligned.
        header_alignments: Dict or list of WD_ALIGN_PARAGRAPH values per column for header row.
                          If None, all center-aligned (default behavior).
    """
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Auto-layout off for fixed widths
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    tblLayout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    existing_layout = tblPr.find(qn('w:tblLayout'))
    if existing_layout is not None:
        tblPr.remove(existing_layout)
    tblPr.append(tblLayout)
    
    # Set total table width
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(total_width * 1440)}" w:type="dxa"/>')
    existing_tblW = tblPr.find(qn('w:tblW'))
    if existing_tblW is not None:
        tblPr.remove(existing_tblW)
    tblPr.append(tblW)
    
    # Calculate column widths if not provided
    if not col_widths:
        col_widths = [total_width / len(headers)] * len(headers)
    
    # Style header row
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        p = cell.paragraphs[0]
        # Determine header alignment: use header_alignments if specified, else center
        h_align = WD_ALIGN_PARAGRAPH.CENTER
        if header_alignments is not None:
            if isinstance(header_alignments, dict):
                if i in header_alignments and header_alignments[i] is not None:
                    h_align = header_alignments[i]
            elif isinstance(header_alignments, (list, tuple)):
                if i < len(header_alignments) and header_alignments[i] is not None:
                    h_align = header_alignments[i]
        p.alignment = h_align
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = Pt(header_size + 2)
        run = p.add_run(header)
        run.font.size = Pt(header_size)
        run.font.color.rgb = WHITE
        run.font.bold = True
        run.font.name = "Calibri"
        set_cell_shading(cell, ELECTRIC_BLUE_HEX)
        set_cell_width(cell, col_widths[i] if i < len(col_widths) else 1.0)
        set_cell_vertical_alignment(cell, "center")
    
    # Style data rows
    for row_idx, row_data in enumerate(rows):
        for col_idx, cell_text in enumerate(row_data):
            cell = table.rows[row_idx + 1].cells[col_idx]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = Pt(body_size + 2)
            run = p.add_run(str(cell_text))
            run.font.size = Pt(body_size)
            run.font.color.rgb = CLASSIC_BLUE
            run.font.name = "Calibri"
            set_cell_width(cell, col_widths[col_idx] if col_idx < len(col_widths) else 1.0)
            set_cell_vertical_alignment(cell, "center")
            # Apply column alignment if specified
            if col_alignments is not None:
                if isinstance(col_alignments, dict):
                    if col_idx in col_alignments and col_alignments[col_idx] is not None:
                        p.alignment = col_alignments[col_idx]
                elif isinstance(col_alignments, (list, tuple)):
                    if col_idx < len(col_alignments) and col_alignments[col_idx] is not None:
                        p.alignment = col_alignments[col_idx]
            # Alternating row colors
            if row_idx % 2 == 1:
                set_cell_shading(cell, EGGSHELL_HEX)
    
    return table


def add_page_header(doc):
    """Add page header with logo left and text right."""
    section = doc.sections[-1]
    header = section.header
    header.is_linked_to_previous = False
    
    # Create a table for the header layout
    htable = header.add_table(1, 2, width=Inches(7))
    htable.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Logo cell (left)
    logo_cell = htable.rows[0].cells[0]
    logo_cell.width = Inches(2.5)
    if os.path.exists(LOGO_PATH):
        p = logo_cell.paragraphs[0]
        run = p.add_run()
        run.add_picture(LOGO_PATH, width=Inches(1.8))
    
    # Text cell (right) — intentionally left blank per branding preferences
    text_cell = htable.rows[0].cells[1]
    text_cell.width = Inches(4.5)
    p = text_cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run("Hotel Franchise Practice")
    run.font.size = Pt(12)
    run.font.color.rgb = ELECTRIC_BLUE
    run.font.bold = True
    run.font.name = "Calibri"
    
    # Remove borders from header table
    for row in htable.rows:
        for cell in row.cells:
            remove_cell_borders(cell)
    
    # Add page footer with automatic page numbers
    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(4)
    fp.paragraph_format.space_after = Pt(0)
    # "Page " prefix
    run_prefix = fp.add_run("Page ")
    run_prefix.font.size = Pt(8)
    run_prefix.font.color.rgb = ARCTIC_GRAY
    run_prefix.font.name = "Calibri"
    # Auto page number field
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run_num = fp.add_run()
    run_num._r.append(fldChar1)
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
    run_num2 = fp.add_run()
    run_num2._r.append(instrText)
    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run_num3 = fp.add_run()
    run_num3._r.append(fldChar2)
    # Style the page number runs
    for r in [run_num, run_num2, run_num3]:
        r.font.size = Pt(8)
        r.font.color.rgb = ARCTIC_GRAY
        r.font.name = "Calibri"


def add_callout_box(doc, text, size=10):
    """Add an eggshell background callout/disclaimer box."""
    table = doc.add_table(rows=1, cols=1)
    cell = table.rows[0].cells[0]
    set_cell_shading(cell, EGGSHELL_HEX)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.color.rgb = CLASSIC_BLUE
    run.font.name = "Calibri"
    run.font.italic = True
    return table


def add_page_break(doc):
    """Add a page break with a spacer paragraph to push content below the header.
    Word suppresses space_before at the top of a new page, so we add an empty
    spacer paragraph with a small font size and fixed spacing to create clearance."""
    doc.add_page_break()
    # Add invisible spacer paragraph - Word won't suppress this
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(12)
    spacer.paragraph_format.line_spacing = Pt(2)
    run = spacer.add_run()
    run.font.size = Pt(2)


def fmt_currency(amount):
    """Format a value (TIV, building, contents, limits) as whole dollars.
    Values never show cents in a proposal (Stefan, Oct 6 2026); premiums use
    fmt_currency_cents. A string that is not a plain amount ("$1,000,000 per
    occurrence") is returned unchanged apart from a trailing ".00"."""
    if isinstance(amount, bool):
        return str(amount)
    if isinstance(amount, (int, float)):
        return f"${int(round(amount)):,}"
    if isinstance(amount, str):
        s = amount.strip()
        core = s[1:].strip() if s.startswith("$") else s
        try:
            val = float(core.replace(',', ''))
            return f"${int(round(val)):,}"
        except (ValueError, AttributeError):
            return _PC_CENTS_RE.sub(r"\1", s) if s.startswith("$") else amount
    return str(amount)


def fmt_currency_cents(amount):
    """Format a number as currency, ALWAYS showing two decimal places.
    Used in the Premium Summary section so premiums display with cents
    (e.g., $478,720.00) regardless of whether the source value is whole."""
    if isinstance(amount, (int, float)):
        return f"${amount:,.2f}"
    if isinstance(amount, str):
        s = amount.strip()
        if s.startswith("$"):
            s = s[1:]
        try:
            val = float(s.replace(',', ''))
            return f"${val:,.2f}"
        except (ValueError, AttributeError):
            return amount
    return str(amount)


def _parse_currency(s):
    """Parse a currency string like '$168,411' or '168411' into a float."""
    import re
    if isinstance(s, (int, float)):
        return float(s)
    if isinstance(s, str):
        cleaned = re.sub(r'[^\d.]', '', s.replace(',', ''))
        if cleaned:
            try:
                return float(cleaned)
            except ValueError:
                return 0
    return 0


def _strip_country_suffix(addr):
    """Remove trailing ", United States" / ", USA" / ", U.S.A." from an address.
    Domestic-only proposals don't need the country suffix and it just clutters tables."""
    import re
    if not isinstance(addr, str):
        return addr
    # Strip trailing country variants, allowing for trailing whitespace/comma
    cleaned = re.sub(r'\s*,\s*(United States(\s+of\s+America)?|U\.?\s*S\.?\s*A\.?|USA)\s*\.?\s*$',
                     '', addr, flags=re.IGNORECASE)
    return cleaned.strip().rstrip(',').strip()


# Form-prefix reject lists per coverage. Each entry lists prefixes that should
# NEVER appear in that coverage's forms_endorsements list — they belong to a
# sibling coverage in the same submission and have leaked across during GPT
# extraction. Applied at render time as a safety net regardless of whether the
# extractor's Pass 2 prefix validation caught the contamination.
#
# Prefixes are matched case-insensitively against the start of `form_number`.
# Keep prefix strings short and specific. When a form number is empty (plain-
# text exclusion entry), the row is always kept — those carry exclusion names
# in the description field and are most often the umbrella exclusion list.
COVERAGE_FORM_REJECT_PREFIXES = {
    "property": (
        # GL / Liquor / Auto / EPLI / Cyber / WC don't belong in property
        "CG ", "CG0", "CG2", "AD ", "AI ", "DE ", "JA ", "GLF", "NXLL", "NASC",
        "FUT ", "FUT1", "FUT-SS",
        "LL ", "LL-",
        "CA ", "CA-",
        "EMD", "EMO", "EGD", "PN0",
        "CYB ",
        "WC ",
        "CSXC", "EXL ", "HS XS",
        "FLSL", "FLNOTICE", "GL STATE", "GL ST",
        "EP100", "EP1",
    ),
    "excess_property": (
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "LL ", "CA ",
        "EMD", "EMO", "EGD", "CYB ", "WC ",
    ),
    "excess_property_2": (
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "LL ", "CA ",
        "EMD", "EMO", "EGD", "CYB ", "WC ",
    ),
    "general_liability": (
        # Property / EPLI / Auto / WC / Cyber / Umbrella don't belong in GL
        "CP ", "CP0", "CP1", "PR 0", "PR 9", "HSIC", "SSPN", "LMA",
        "6133", "TC ", "VR ", "EC ", "EB ", "EB0", "EB-", "MS PR",
        "EMD", "EMO", "EGD", "PN0",
        "CA ", "CA-",
        "WC ",
        "CYB ",
        "CSXC", "EXL ", "HS XS",  # umbrella prefixes
    ),
    "umbrella": (
        # Property. NOTE: never a bare "HSIC" here — Houston Specialty EXCESS forms are
        # "HSIC CX ES ..." / "HSIC EX DS ..." and a bare prefix wiped every one of them
        # off the Neptune Lodging proposal (Sep 15 2026). Property-jacket HSIC only.
        "CP ", "CP0", "CP1", "PR 0", "PR 9", "HSIC SP", "HSIC PR", "HSIC CP", "SSPN", "LMA",
        "6133", "TC ", "VR ", "EC ", "EB ", "EB0", "EB-",
        # GL
        "CG ", "CG0", "CG2", "AD ", "AI ", "DE ", "JA ", "GLF",
        "FUT ", "FUT1", "FUT-SS", "FUT SS",
        "EP1", "EP100", "EPL ", "CYB ", "WPA ",
        "FLSL", "FLNOTICE", "GL STATE", "GL ST",
        # Liquor / Auto / EPLI / WC
        "LL ", "LL-", "CA ", "CA-", "EMD", "EMO", "EGD", "PN0", "WC ",
    ),
    "crime": (
        "CP", "PR ", "PR0", "PR9", "HSIC", "SSPN", "LMA", "NMA", "6133",
        "CG", "AD", "AI", "DE", "JA",
        "SCX", "NXLL", "CSXC",
        "BR", "EMD", "EMO", "EGD", "PN00",
        "CA ", "WC ", "LL ", "CYB ",
    ),
    "epli": (
        # Property / GL / Crime / Umbrella / Auto / WC don't belong in EPLI
        "CP ", "CP0", "PR 0", "PR 9", "HSIC", "SSPN", "LMA", "6133",
        "TC ", "VR ", "EC ",
        "CG ", "CG0", "CG2", "AD ", "AI ", "DE ", "JA ", "GLF",
        "FUT ", "FUT1",
        "CSXC", "EXL ", "HS XS", "CX ",
        "CR ", "CR-",  # crime
        "CA ", "CA-", "WC ", "LL ",
    ),
    "workers_comp": (
        "CP ", "CP0", "PR ", "HSIC", "SSPN", "LMA", "6133",
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "FUT1",
        "CSXC", "EXL ", "HS XS",
        "EMD", "EMO", "EGD",
        "CA ", "LL ", "CYB ",
    ),
    "workers_compensation": (
        "CP ", "CP0", "PR ", "HSIC", "SSPN", "LMA", "6133",
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "FUT1",
        "CSXC", "EXL ", "HS XS",
        "EMD", "EMO", "EGD",
        "CA ", "LL ", "CYB ",
    ),
    "commercial_auto": (
        "CP ", "CP0", "PR ", "HSIC", "SSPN", "LMA", "6133",
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "FUT1",
        "CSXC", "EXL ", "HS XS",
        "EMD", "EMO", "EGD",
        "WC ", "LL ", "CYB ",
    ),
    "cyber": (
        "CP ", "CP0", "PR ", "HSIC", "SSPN", "LMA", "6133",
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "FUT1",
        "CSXC", "EXL ", "HS XS",
        "EMD", "EMO", "EGD",
        "WC ", "LL ", "CA ",
    ),
    "equipment_breakdown": (
        "CG ", "AD ", "AI ", "DE ", "JA ", "GLF", "FUT ", "FUT1",
        "CSXC", "EXL ", "HS XS",
        "EMD", "EMO", "EGD",
        "WC ", "LL ", "CA ", "CYB ",
    ),
    "liquor_liability": (
        # Property and the non-LL liability prefixes
        "CP ", "PR ", "HSIC", "SSPN", "LMA", "6133", "TC ", "VR ", "EC ",
        "CSXC", "EXL ", "HS XS",
        "EMD", "EMO", "EGD", "WC ", "CA ", "CYB ",
    ),
}
# Alt slots inherit the base coverage's reject list
for _base in ("property", "general_liability", "umbrella", "workers_compensation", "cyber"):
    for _n in (1, 2, 3, 4):
        COVERAGE_FORM_REJECT_PREFIXES[f"{_base}_alt_{_n}"] = COVERAGE_FORM_REJECT_PREFIXES[_base]
# Umbrella layers share umbrella's reject list
for _l in (2, 3, 4):
    COVERAGE_FORM_REJECT_PREFIXES[f"umbrella_layer_{_l}"] = COVERAGE_FORM_REJECT_PREFIXES["umbrella"]


# Description-text keywords that identify a form as PROPERTY-side, regardless of form_number.
# Used to strip property endorsements that leak into umbrella/GL/etc. — common with HotelBound
# Manuscript Wording where "important coverage limitations" appear as plain-text bullet points
# WITHOUT form numbers (Late Notice, Cosmetic Damage Exclusion, Vacancy Clause, Wind Driven
# Elements Limitation, etc.). These would otherwise pass through the form_number prefix filter.
# Match is case-insensitive substring on the description field.
_PROPERTY_DESCRIPTION_KEYWORDS = (
    "late notice",
    "roof, roof covering",
    "roof covering or roofing",
    "roofing system",
    "cosmetic damage",
    "hvac equipment",
    "vacancy clause",
    "property cyber and data",
    "electronic data endorsement",
    "electronic data – limited",
    "electronic data - limited",
    "pre-existing damage",
    "pre existing damage",
    "marijuana exclusion",
    "wind driven elements",
    "war risk and terrorist",
    "fungus, wet rot",
    "wet rot, dry rot",
    "loss due to virus or bacteria",
    "virus or bacteria exclusion",
    "asbestos exclusion",
    "special exclusions – fungi",
    "special exclusions - fungi",
    "extortion and ransomware",
    "digital assets and operations",
    "evidence of coverage",
    "shared limits disclosure",
    "shared capacity",
    "claim reporting sheet",
    "hb manuscript",
    "hotelbound manuscript",
    "terrorism endorsement",
    "aggregate layer disclosure",
    "scheduled limits per location",
    "subject to margin clause",
    "margin clause",
    "equipment breakdown endorsement",
    "schedule of carriers with terrorism",
    "occurrence limit of liability endorsement",
    "olle scheduled limits",
    "scheduled limits — subject to margin",
    "named windstorm",
    "ordinance or law",
    "windstorm coverage",
    "building ordinance",
    "blanket coverage",
    "hb evidence",
    "hb shared",
    "hb claim",
    "hb terrorism",
    "hb aggregate",
    "hb equipment",
    "hb schedule",
)


# Coverage keys that should strip property-description forms (no form_number) when they
# match property keywords. Property coverage itself is excluded — these descriptions ARE
# property forms when they're in the property section.
_REJECT_PROPERTY_DESCRIPTIONS_IN = {
    "umbrella", "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4",
    "umbrella_alt_1", "umbrella_alt_2", "umbrella_alt_3",
    "general_liability", "general_liability_alt_1", "general_liability_alt_2",
    "epli", "cyber", "cyber_alt_1", "crime",
    "workers_comp", "workers_compensation", "workers_compensation_alt_1",
    "commercial_auto", "equipment_breakdown", "liquor_liability", "excess_liquor_liability",
    "excess_property", "excess_property_2",  # excess property doesn't list primary's manuscript bullets
}


def _matches_property_description(form_dict):
    """Return True if a form's description matches a property-specific keyword.
    Used to catch property forms that leak into non-property coverage sections
    when they have NO form_number (e.g., HotelBound Manuscript bullet items)."""
    if not isinstance(form_dict, dict):
        return False
    desc = str(form_dict.get("description", "") or "").lower().strip()
    if not desc:
        return False
    return any(kw in desc for kw in _PROPERTY_DESCRIPTION_KEYWORDS)


_UMBRELLA_NATIVE_TOKEN_RE = re.compile(
    r"(?:^|[\s\-_/])(?:CX|XS|CU|UMB|UMBR|UMBRELLA|EXL|EXS|EXC|EXCESS|CSXC|NXLL|SCU|SCX|XSL|EX)(?=$|[\s\-_/\d])"
)
_EXCLUSION_DESC_RE = re.compile(r"EXCLU|LIMITATION|SUBLIMIT|REDUCED LIMIT|RETAINED LIMIT|NOT COVERED", re.I)


def _is_umbrella_native_form_number(form_number):
    fn = str(form_number or "").upper().strip()
    return bool(fn) and bool(_UMBRELLA_NATIVE_TOKEN_RE.search(fn))


def _is_exclusion_form(form_dict):
    if not isinstance(form_dict, dict):
        return False
    return bool(_EXCLUSION_DESC_RE.search(str(form_dict.get("description") or "")))


def _filter_cross_contaminated_forms(forms, coverage_key):
    """Strip forms whose prefixes belong to a sibling coverage in the same
    submission. Rows with an empty form_number are kept by default (plain-text
    exclusion entries are common on umbrella schedules) UNLESS their description
    matches a property-specific keyword and the current coverage is not property —
    that catches HotelBound Manuscript bullet items (Late Notice, Cosmetic Damage,
    Wind Driven Elements, Vacancy Clause, etc.) that GPT routinely copies into the
    umbrella forms section.
    Returns the filtered list and a count of dropped rows for logging."""
    if not forms:
        return forms, 0
    reject = COVERAGE_FORM_REJECT_PREFIXES.get(coverage_key)
    kept = []
    dropped = 0
    _strip_prop_desc = coverage_key in _REJECT_PROPERTY_DESCRIPTIONS_IN
    _is_umb = str(coverage_key or "").startswith("umbrella")
    for f in forms:
        fn = str((f.get("form_number") if isinstance(f, dict) else "") or "").upper().strip()
        # Rows the forms-schedule audit verified against the carrier quote, umbrella-
        # native form numbers in an umbrella section, and ANY exclusion/limitation row
        # are never dropped at render time — this is the last step before the client
        # sees the document and there is no human review after it (Sep 15 2026).
        if isinstance(f, dict) and (f.get("schedule_verified") or f.get("template_form")):
            kept.append(f)
            continue
        if _is_umb and _is_umbrella_native_form_number(fn):
            kept.append(f)
            continue
        if not fn:
            # Plain-text entry — keep by default, but reject if it looks like a
            # property endorsement leaking into a non-property coverage section.
            if _strip_prop_desc and _matches_property_description(f) and not _is_exclusion_form(f):
                dropped += 1
                continue
            kept.append(f)
            continue
        if reject and any(fn.startswith(p.upper()) for p in reject):
            if _is_exclusion_form(f):
                logger.warning(f"Forms filter ({coverage_key}): KEPT exclusion row despite foreign prefix -> {fn} | {f.get('description', '')}")
                kept.append(f)
                continue
            logger.warning(f"Forms filter ({coverage_key}): dropped -> {fn} | {f.get('description', '')}")
            dropped += 1
            continue
        # Form-number-prefix check passed — also reject if description is property-side
        # in a non-property coverage (catches forms with junk/unrelated form_number).
        if _strip_prop_desc and _matches_property_description(f):
            dropped += 1
            continue
        kept.append(f)
    return kept, dropped


# Trigger keywords for high-risk hotel exclusions that brokers/clients need to
# see at a glance. Any forms_endorsement or exclusion description containing one
# of these phrases gets a yellow cell highlight + bold red text in the docx.
HIGH_RISK_EXCLUSION_KEYWORDS = [
    "human trafficking",
    "trafficking",
    "abuse and molestation",
    "abuse & molestation",
    "abuse/molestation",
    "sexual abuse",
    "molestation",
    "assault and battery",
    "assault & battery",
    "assault/battery",
    "assault or battery",
    "assault",
    "battery exclusion",
    # Patch AB (Stefan 2026-07-21): flag these on liability/umbrella forms too
    "total pollution",
    "employment related practices exclusion",
    "employment-related practices exclusion",
    "exclusion - employment-related practices",
    "exclusion - employment related practices",
    # Sep 15 2026 (Stefan, Neptune Lodging): umbrella/excess exclusions that must
    # ALWAYS be flagged — firearms, and any exclusion of underlying coverage that is
    # sublimited (it removes excess over the $300K A&B sublimit, liquor sublimits, etc.)
    "firearm",
    "weapons",
    "sublimit",
    "sub-limit",
    "reduced limit",
    "sexual misconduct",
    "bed bug",
    "bedbug",
    "active shooter",
    "active assailant",
    "liquor liability exclusion",
    "total liquor",
    "exclusion - liquor",
    "communicable disease exclusion",
    "exclusion - communicable disease",
    # Oct 6 2026 (Stefan, Inn of the Dove): CG 40 14 / CG 40 16 cannabis exclusions
    # on hotel GL must be flagged and reach the client email
    "cannabis",
    "marijuana",
]
HIGHLIGHT_YELLOW_HEX = "FFFF00"

# Sublimit language is an umbrella/excess concern (the excess does not sit over a
# sublimited underlying coverage). On a property policy sublimits are ordinary
# coverage extensions and are not flagged (Stefan, Oct 6 2026, Bloom Ventures).
_SUBLIMIT_KEYWORDS = ("sublimit", "sub-limit", "reduced limit")
_PROPERTY_COVERAGE_KEYS = ("property", "property_alt_1", "property_alt_2", "flood", "earthquake",
                           "equipment_breakdown", "boiler", "inland_marine", "builders_risk")


def _skip_keywords_for(coverage_key):
    key = str(coverage_key or "").lower()
    if any(key.startswith(p) for p in _PROPERTY_COVERAGE_KEYS):
        return _SUBLIMIT_KEYWORDS
    return ()


def _is_high_risk_exclusion(text, coverage_key=None):
    """True if the given text mentions a high-risk hotel exclusion that requires
    visual flagging (trafficking, abuse/molestation, assault & battery, cannabis).
    `coverage_key` drops the keywords that do not apply to that line (sublimits
    on property)."""
    if not isinstance(text, str) or not text:
        return False
    # "Exclusion- Liquor Liability" (Kinsale excess, Nov 30 2026) reads as "exclusion - liquor":
    # a dash written tight against a word is spaced before the keywords are tried.
    t = re.sub(r"(?<=[a-z)])\s*[-\u2013\u2014]\s+(?=[a-z])", " - ", text.lower())
    skip = _skip_keywords_for(coverage_key)
    return any(kw in t for kw in HIGH_RISK_EXCLUSION_KEYWORDS if kw not in skip)


# Roof-related forms (limitation endorsements, ACV/cosmetic schedules) must
# always be flagged in the forms tables — Stefan, Aug 2026.
_ROOF_FORM_TERMS = ("roof", "cosmetic damage")
_BASE_HIGH_RISK_CHECK = _is_high_risk_exclusion


def _is_roof_form(text):
    t = str(text or "").lower()
    return any(k in t for k in _ROOF_FORM_TERMS)


def _is_high_risk_exclusion(text, coverage_key=None):  # extended: roof forms always highlighted
    return _is_roof_form(text) or _BASE_HIGH_RISK_CHECK(text, coverage_key)


def _apply_high_risk_highlight(table, row_text_indices=(0, 1), start_row=1, coverage_key=None):
    """Scan a table for high-risk exclusion language in the specified columns
    (default: form number + description) and apply yellow highlight + bold red
    text to any matching row. `start_row` skips the header. Safe to call even
    when the table has no matching rows. `coverage_key` makes the check
    line-aware (property sublimits are never flagged)."""
    _RED = RGBColor(0xCC, 0x00, 0x00)
    for r_idx in range(start_row, len(table.rows)):
        row = table.rows[r_idx]
        # Gather text from the indicated columns to decide if this row matches
        row_text = " ".join(
            row.cells[c_idx].text for c_idx in row_text_indices
            if c_idx < len(row.cells)
        )
        if not _is_high_risk_exclusion(row_text, coverage_key):
            continue
        # Apply yellow background + bold red text to every cell in the row
        for cell in row.cells:
            set_cell_shading(cell, HIGHLIGHT_YELLOW_HEX)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.bold = True
                    run.font.color.rgb = _RED


# ─── Section Generators ───────────────────────────────────────

def generate_cover_page(doc, data):
    """Section 1: Cover Page - fits on a single page, no page header."""
    ci = data.get("client_info", {})
    client_name = ci.get("named_insured", "Client Name")
    dba = ci.get("dba", "")
    address = ci.get("address", "")
    effective_date = ci.get("effective_date", "")
    # Convert various date formats to "Month DD, YYYY" display format
    if effective_date:
        _date_formats = ["%m/%d/%Y", "%m-%d-%Y", "%Y-%m-%d", "%m/%d/%y", "%m-%d-%y", "%B %d, %Y", "%b %d, %Y"]
        for _fmt in _date_formats:
            try:
                _ed = datetime.datetime.strptime(effective_date.strip(), _fmt)
                effective_date = _ed.strftime("%B %d, %Y")
                ci["effective_date"] = effective_date
                break
            except (ValueError, TypeError):
                continue
    proposal_date = datetime.date.today().strftime("%B %d, %Y")
    
    # Ensure cover page section has NO header or footer
    cover_section = doc.sections[0]
    cover_header = cover_section.header
    cover_header.is_linked_to_previous = False
    # Clear any existing header content
    for p in cover_header.paragraphs:
        p.clear()
    # Clear footer on cover page
    cover_footer = cover_section.footer
    cover_footer.is_linked_to_previous = False
    for p in cover_footer.paragraphs:
        p.clear()
    
    # Logo centered
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(40)
    p.paragraph_format.space_after = Pt(6)
    if os.path.exists(LOGO_PATH):
        run = p.add_run()
        run.add_picture(LOGO_PATH, width=Inches(2.5))
    
    # Electric Blue line
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>' 
        f'<w:bottom w:val="single" w:sz="36" w:space="1" w:color="{ELECTRIC_BLUE_HEX}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    
    # Title - single line
    add_formatted_paragraph(doc, "Commercial Insurance Proposal", size=32, color=CLASSIC_BLUE,
                           bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=16, space_after=36)
    
    # Prepared For box
    box_table = doc.add_table(rows=1, cols=1)
    box_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row in box_table.rows:
        for cell in row.cells:
            cell.width = Inches(5.5)
    tbl = box_table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')
    tblW = parse_xml(f'<w:tblW {nsdecls("w")} w:w="7920" w:type="dxa"/>')
    existing_tblW = tblPr.find(qn('w:tblW'))
    if existing_tblW is not None:
        tblPr.remove(existing_tblW)
    tblPr.append(tblW)
    cell = box_table.rows[0].cells[0]
    set_cell_shading(cell, EGGSHELL_HEX)
    
    # Top and bottom blue borders
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="24" w:space="0" w:color="{ELECTRIC_BLUE_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="24" w:space="0" w:color="{ELECTRIC_BLUE_HEX}"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)
    
    # "Prepared For" label
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run("Prepared For")
    run.font.size = Pt(14)
    run.font.color.rgb = CHARCOAL
    run.font.name = "Calibri"
    
    # Client name
    p2 = cell.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(4)
    p2.paragraph_format.space_after = Pt(2)
    run2 = p2.add_run(client_name)
    run2.font.size = Pt(28)
    run2.font.color.rgb = ELECTRIC_BLUE
    run2.font.bold = True
    run2.font.name = "Calibri"
    
    # Address if present
    if address:
        p_addr = cell.add_paragraph()
        p_addr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_addr.paragraph_format.space_before = Pt(2)
        p_addr.paragraph_format.space_after = Pt(8)
        run_addr = p_addr.add_run(address)
        run_addr.font.size = Pt(11)
        run_addr.font.color.rgb = CLASSIC_BLUE
        run_addr.font.name = "Calibri"
    
    # DBA if present
    if dba:
        p3 = cell.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p3.paragraph_format.space_after = Pt(8)
        run3 = p3.add_run(f"DBA: {dba}")
        run3.font.size = Pt(14)
        run3.font.color.rgb = CLASSIC_BLUE
        run3.font.name = "Calibri"
    
    # Dates - two column table
    date_table = doc.add_table(rows=2, cols=2)
    date_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    
    # Labels row
    for i, label in enumerate(["Proposal Date", "Effective Date"]):
        dc = date_table.rows[0].cells[i]
        p = dc.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(label)
        run.font.size = Pt(10)
        run.font.color.rgb = ARCTIC_GRAY
        run.font.bold = True
        run.font.name = "Calibri"
        remove_cell_borders(dc)
    
    # Values row
    for i, val in enumerate([proposal_date, effective_date]):
        dc = date_table.rows[1].cells[i]
        p = dc.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(val)
        run.font.size = Pt(12)
        run.font.color.rgb = CLASSIC_BLUE
        run.font.bold = True
        run.font.name = "Calibri"
        remove_cell_borders(dc)
    
    # Gray line
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(15)
    p.paragraph_format.space_after = Pt(0)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="12" w:space="1" w:color="{ARCTIC_GRAY_HEX}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)
    
    # Presented By
    add_formatted_paragraph(doc, "Presented By", size=12, color=CLASSIC_BLUE,
                           alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=10, space_after=2)
    add_formatted_paragraph(doc, "HUB International Midwest Limited", size=13, color=CLASSIC_BLUE,
                           bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)
    add_formatted_paragraph(doc, "Hotel Franchise Practice", size=11,
                           color=ELECTRIC_BLUE, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)


def generate_service_team(doc, data):
    """Section 2: Service Team - starts a new section with page header."""
    # Add a new section (not just a page break) so the cover page stays header-free
    new_section = doc.add_section()
    new_section.top_margin = Inches(0.7)
    new_section.bottom_margin = Inches(0.6)
    new_section.left_margin = Inches(0.75)
    new_section.right_margin = Inches(0.75)
    add_page_header(doc)
    add_section_header(doc, "Your Service Team")
    
    headers = ["Role", "Name", "Phone", "Email"]
    rows = []
    for member in _build_service_team(data):
        rows.append([member["role"], member["name"], member["phone"], member["email"]])
    
    # Widths sized to the longest entries at 10 pt (Nov 20 2026): Monique Miller-Stewart's address
    # needs 2.6 in on one line and "Maureen Harvey, CIC, CRM" 1.5 in; a phone number needs 1.0 in.
    create_styled_table(doc, headers, rows, col_widths=[1.75, 1.7, 1.2, 2.85],
                       header_size=11, body_size=10)
    
    # Office locations
    add_formatted_paragraph(doc, "", space_before=12)
    for loc in OFFICE_LOCATIONS:
        add_formatted_paragraph(doc, loc, size=10, color=CLASSIC_BLUE, space_after=2)


def generate_premium_summary(doc, data):
    """Section 3: Premium Summary - Expiring vs Proposed"""
    add_page_break(doc)
    add_section_header(doc, "Premium Summary")
    
    add_subsection_header(doc, "Coverage Premium Comparison")
    add_formatted_paragraph(doc,
        "Premiums shown include applicable taxes and fees.",
        size=9, color=CHARCOAL, space_after=6)
    
    coverages = data.get("coverages", {})
    expiring = data.get("expiring_premiums", {})
    expiring_details = data.get("expiring_details", {})
    
    logger.info(f"Premium Summary - coverages keys: {list(coverages.keys())}")
    logger.info(f"Premium Summary - expiring keys: {list(expiring.keys())} values: {expiring}")
    logger.info(f"Premium Summary - expiring_details keys: {list(expiring_details.keys())}")
    
    coverage_names = {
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
        "excess_liquor_liability": "Excess Liquor Liability",
        "excess_liability": "Excess Liability",
        "excess": "Excess Liability",
        "workers_comp": "Workers Compensation",
        "workers_compensation": "Workers Compensation",
        "workers_compensation_alt_1": "Workers Comp (Option 2)",
        "commercial_auto": "Commercial Auto",
        "flood": "Flood",
        "wind": "Wind / Named Storm",
        "epli": "EPLI",
        "cyber": "Cyber",
        "cyber_alt_1": "Cyber (Option 2)",
        "terrorism": "Terrorism / TRIA",
        "crime": "Crime",
        "inland_marine": "Inland Marine",
        "equipment_breakdown": "Equipment Breakdown",
        "liquor_liability": "Liquor Liability",
        "innkeepers_liability": "Innkeepers Liability",
        "environmental": "Environmental / Pollution",
        "workplace_violence": "Workplace Violence",
        "garage_keepers": "Garage Keepers",
        "enviro_pack": "Enviro Pack",
        "wind_deductible_buydown": "Wind Deductible Buy Down",
        "earthquake": "Earthquake",
        "pollution": "Pollution Liability",
        "abuse_molestation": "Sexual Abuse & Molestation",
        "active_assailant": "Active Assailant",
        "deductible_buydown": "Deductible Buy Down",
    }
    # Dynamically relabel secondary GL quotes by carrier so split-panel
    # placements (different carriers covering different locations) aren't
    # mis-represented as competing 'Option 2' alternatives.
    if "general_liability_alt_1" in coverages:
        coverage_names["general_liability_alt_1"] = _gl_alt_label(coverages, "general_liability_alt_1", 2)
    if "general_liability_alt_2" in coverages:
        coverage_names["general_liability_alt_2"] = _gl_alt_label(coverages, "general_liability_alt_2", 3)
    for _pa_key, _pa_n in (("property_alt_1", 2), ("property_alt_2", 3)):
        if _pa_key in coverages:
            coverage_names[_pa_key] = _alt_label(coverages, _pa_key, "Property", _pa_n)
    coverage_names = _name_every_quote(coverages, coverage_names)   # 4th property quote, 2nd liquor quote ...

    # Determine if we have expiring data
    has_expiring = bool(expiring) or bool(expiring_details)

    # Collect all coverage keys — deduplicate workers_comp/workers_compensation
    all_keys = list(coverage_names.keys())
    _has_wc = "workers_comp" in coverages
    _has_wc_long = "workers_compensation" in coverages
    if _has_wc and _has_wc_long:
        all_keys = [k for k in all_keys if k != "workers_compensation"]  # prefer short key
    elif _has_wc_long and not _has_wc:
        all_keys = [k for k in all_keys if k != "workers_comp"]  # keep only long key

    # Separate optional coverages from main coverages
    optional_rows = []
    rows = []
    # Parallel list of change signs for each row in `rows` (+1 = increase / RED,
    # -1 = decrease / GREEN, 0 = no change or N/A). Used to color the $/% Change
    # cells after table render.
    row_change_signs = []
    total_proposed = 0
    total_expiring = 0

    # Expiring key mapping: coverage key -> expiring key (some may differ)
    _expiring_key_map = {
        "general_liability": ["general_liability", "gl"],
        "workers_comp": ["workers_comp", "workers_compensation"],
        "workers_compensation": ["workers_comp", "workers_compensation"],
        "commercial_auto": ["commercial_auto", "auto"],
        "equipment_breakdown": ["equipment_breakdown", "boiler_machinery"],
    }

    def _get_expiring_premium(key):
        """Look up expiring premium for a coverage key."""
        # First check expiring_details (has per-coverage structured data)
        if expiring_details:
            detail = expiring_details.get(key)
            if isinstance(detail, dict):
                ep = detail.get("premium") or detail.get("total_premium") or 0
                if ep:
                    return _parse_currency(ep) if isinstance(ep, str) else float(ep)
            # Try alternate key names
            for alt_key in _expiring_key_map.get(key, []):
                detail = expiring_details.get(alt_key)
                if isinstance(detail, dict):
                    ep = detail.get("premium") or detail.get("total_premium") or 0
                    if ep:
                        return _parse_currency(ep) if isinstance(ep, str) else float(ep)
        # Fallback: simple expiring dict
        if expiring:
            val = expiring.get(key)
            if val:
                return _parse_currency(val) if isinstance(val, str) else float(val)
            for alt_key in _expiring_key_map.get(key, []):
                val = expiring.get(alt_key)
                if val:
                    return _parse_currency(val) if isinstance(val, str) else float(val)
        return 0

    for key in all_keys:
        display_name = coverage_names[key]
        cov = coverages.get(key)
        is_optional = cov.get("optional", False) if isinstance(cov, dict) else False

        # Show each coverage line individually
        if not cov:
            continue
        carrier = _clean_carrier_name(cov.get("carrier", ""))
        carrier_short = carrier
        if len(carrier) > 30:
            carrier_short = carrier.replace("Insurance Company", "Ins Co").replace("Specialty ", "Spec ")
        premium = cov.get("premium", 0) or 0
        total_prem = cov.get("total_premium", 0) or 0
        # Use total_premium as the displayed proposed premium (includes taxes/fees)
        proposed = total_prem if total_prem else premium

        if has_expiring:
            exp_prem = _get_expiring_premium(key)
            dollar_change = proposed - exp_prem if (proposed and exp_prem) else 0
            pct_change = ((proposed - exp_prem) / exp_prem * 100) if exp_prem else 0

            row_data = [
                display_name,
                carrier_short,
                fmt_currency_cents(exp_prem) if exp_prem else "—",
                fmt_currency_cents(proposed) if proposed else "—",
                fmt_currency_cents(dollar_change) if (proposed and exp_prem) else "—",
                f"{pct_change:+.1f}%" if (proposed and exp_prem) else "—",
            ]
        else:
            row_data = [
                display_name,
                carrier_short,
                fmt_currency_cents(proposed) if proposed else "—",
            ]

        if is_optional:
            optional_rows.append(row_data)
        else:
            rows.append(row_data)
            # Record change sign for this row so we can color $/% Change cells
            if has_expiring and proposed and exp_prem:
                if dollar_change > 0:
                    row_change_signs.append(1)
                elif dollar_change < 0:
                    row_change_signs.append(-1)
                else:
                    row_change_signs.append(0)
            else:
                row_change_signs.append(0)
            total_proposed += proposed
            if has_expiring:
                total_expiring += _get_expiring_premium(key)

    # Total row
    if has_expiring:
        total_dollar = total_proposed - total_expiring if (total_proposed and total_expiring) else 0
        total_pct = ((total_proposed - total_expiring) / total_expiring * 100) if total_expiring else 0
        # Track total row's change sign for color formatting (same logic as data rows)
        _total_change_sign = 1 if total_dollar > 0 else (-1 if total_dollar < 0 else 0)
        rows.append([
            "Total",
            "",
            fmt_currency_cents(total_expiring) if total_expiring else "—",
            fmt_currency_cents(total_proposed) if total_proposed else "—",
            fmt_currency_cents(total_dollar) if (total_proposed and total_expiring) else "—",
            f"{total_pct:+.1f}%" if (total_proposed and total_expiring) else "—",
        ])
        row_change_signs.append(_total_change_sign)
        headers = ["Coverage", "Carrier", "Expiring\nPremium", "Proposed\nPremium", "$ Change", "% Change"]
        col_widths = [1.4, 2.0, 1.0, 1.0, 0.9, 0.8]
        col_alignments = [None, None, WD_ALIGN_PARAGRAPH.RIGHT,
                          WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT,
                          WD_ALIGN_PARAGRAPH.RIGHT]
    else:
        rows.append([
            "Total",
            "",
            fmt_currency_cents(total_proposed) if total_proposed else "—",
        ])
        headers = ["Coverage", "Carrier", "Proposed Premium"]
        col_widths = [2.0, 2.5, 1.5]
        col_alignments = [None, None, WD_ALIGN_PARAGRAPH.RIGHT]

    table = create_styled_table(doc, headers, rows,
                               col_widths=col_widths,
                               header_size=10, body_size=10,
                               col_alignments=col_alignments)
    
    # Bold and shade the total row
    last_row = table.rows[-1]
    for col_idx, cell in enumerate(last_row.cells):
        set_cell_shading(cell, ELECTRIC_BLUE_HEX)
        for p in cell.paragraphs:
            if col_idx >= 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for run in p.runs:
                run.font.bold = True
                run.font.color.rgb = WHITE

    # Color-code $ Change and % Change cells (columns 4 and 5) based on the
    # parallel row_change_signs list: +1 = RED (increase), -1 = GREEN (decrease),
    # 0 = no coloring. Skip the total row (already shaded WHITE on blue).
    if has_expiring and row_change_signs:
        _CHANGE_RED = RGBColor(0xCC, 0x00, 0x00)
        _CHANGE_GREEN = RGBColor(0x00, 0x80, 0x00)
        # table.rows[0] is the header row; table.rows[1:] correspond to `rows`
        for r_idx, sign in enumerate(row_change_signs):
            tbl_row_idx = r_idx + 1  # +1 to skip header
            if tbl_row_idx >= len(table.rows):
                break
            # Skip total row — keep its white-on-blue formatting intact
            if tbl_row_idx == len(table.rows) - 1:
                continue
            if sign == 0:
                continue
            color = _CHANGE_RED if sign > 0 else _CHANGE_GREEN
            for col in (4, 5):  # $ Change, % Change
                cell = table.rows[tbl_row_idx].cells[col]
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.color.rgb = color
                        run.font.bold = True
    if carrier_names.active():
        carrier_names.drop_table_column(table, 1)

    # Optional coverages section below TOTAL
    if optional_rows:
        add_formatted_paragraph(doc, "", space_before=12)
        add_subsection_header(doc, "Recommended Optional Coverages")
        add_formatted_paragraph(doc,
            "The following coverages are presented for consideration and are not included in the total premium above.",
            size=9, color=CHARCOAL, space_after=6)
        
        # Optional coverages always show only 3 columns: Coverage, Carrier, Premium Indication
        # No expiring, $ change, or % change since these are new coverage recommendations
        opt_simple_rows = []
        for orow in optional_rows:
            cov_name = orow[0]
            carrier_name = orow[1]
            # Proposed premium is at index 3 (with expiring) or index 2 (without)
            if has_expiring:
                proposed_val = orow[3] if len(orow) > 3 else "N/A"
            else:
                proposed_val = orow[2] if len(orow) > 2 else "N/A"
            opt_simple_rows.append([cov_name, carrier_name, proposed_val])
        
        # "Premium Indication" (Stefan, Oct 20 2026): these lines are not quoted or bound,
        # so the column must not read like a proposed premium.
        opt_headers = ["Coverage", "Carrier", "Premium Indication"]
        opt_table = create_styled_table(doc, opt_headers, opt_simple_rows,
                                      col_widths=[2.0, 2.5, 1.5],
                                      header_size=10, body_size=10,
                                      col_alignments=[None, None, WD_ALIGN_PARAGRAPH.RIGHT])
        if carrier_names.active():
            carrier_names.drop_table_column(opt_table, 1)
        add_formatted_paragraph(doc,
            "The recommended optional coverages shown above are presented for your "
            "consideration only; no coverage is bound and no quotes have been ordered. "
            "If you are interested in obtaining quotes for any of these coverages, "
            "please submit your request to your HUB International service team in writing.",
            size=9, italic=True, color=CHARCOAL, space_before=4, space_after=6)
    
    add_formatted_paragraph(doc, "", space_before=6)
    add_callout_box(doc,
        "This comparison is for reference only. Actual coverage terms, conditions, and exclusions "
        "are governed by the policies as issued. Please review all policies carefully upon receipt.")


def generate_payment_options(doc, data):
    """Section 4: Payment Options"""
    add_page_break(doc)
    add_section_header(doc, "Payment Options")
    
    # HUB standard payment policy — always shown, prominent (Stefan, Aug 2026)
    add_formatted_paragraph(
        doc, "PAYMENT IS DUE WITHIN 5 DAYS OF BINDING.",
        size=13, color=RGBColor(0xCC, 0x00, 0x00), bold=True,
        space_before=6, space_after=2)
    add_formatted_paragraph(
        doc, "Certificates of insurance will NOT be released to lenders or "
        "franchisors until signed binding documents and payment are received.",
        size=11, color=RGBColor(0xCC, 0x00, 0x00), bold=True, space_after=10)
    
    payment_opts = data.get("payment_options", [])
    if payment_opts:
        # Filter out commission-related entries and clean commission text from terms
        import re
        filtered_opts = []
        if isinstance(payment_opts, (str, dict)):
            payment_opts = [payment_opts]
        for po in payment_opts:
            if not isinstance(po, dict):
                po = {"terms": str(po or "")}   # a bare sentence from the model
            terms = str(po.get("terms", "") or "")
            carrier = str(po.get("carrier", "") or "")
            # Skip entries that are purely about commission
            if carrier.lower().strip() in ("commission", "broker fee", "broker"):
                continue
            # Remove commission-related sentences from terms text
            terms = re.sub(r'[^.]*commission[^.]*\.?', '', terms, flags=re.IGNORECASE).strip()
            terms = re.sub(r'[^.]*broker fee[^.]*\.?', '', terms, flags=re.IGNORECASE).strip()
            if terms or po.get("mep"):
                filtered_opts.append({"carrier": carrier, "coverage_type": po.get("coverage_type", ""), "terms": terms, "mep": po.get("mep", "")})
        
        # One row per carrier and policy type: the model sometimes returns each plan of a
        # payment table as its own row (Markel WC: six rows, Oct 20 2026).
        _grouped, _order = {}, []
        for po in filtered_opts:
            _gk = (str(po.get("carrier") or "").strip().lower(), str(po.get("coverage_type") or "").strip().lower())
            if _gk not in _grouped:
                _grouped[_gk] = dict(po)
                _grouped[_gk]["_terms"] = [po.get("terms", "")] if po.get("terms") else []
                _grouped[_gk]["_mep"] = [str(po.get("mep"))] if po.get("mep") not in (None, "") else []
                _order.append(_gk)
            else:
                if po.get("terms") and po["terms"] not in _grouped[_gk]["_terms"]:
                    _grouped[_gk]["_terms"].append(po["terms"])
                if po.get("mep") not in (None, "") and str(po["mep"]) not in _grouped[_gk]["_mep"]:
                    _grouped[_gk]["_mep"].append(str(po["mep"]))
        filtered_opts = []
        for _gk in _order:
            _g = _grouped[_gk]
            _g["terms"] = "\n".join(_g.pop("_terms"))
            _g["mep"] = "; ".join(_g.pop("_mep"))
            filtered_opts.append(_g)
        if filtered_opts:
            _no_names = carrier_names.active()
            headers = ["Policy Type" if _no_names else "Carrier — Policy Type", "Payment Terms", "Min. Earned Premium"]
            rows = []
            for po in filtered_opts:
                carrier_name = po.get("carrier", "")
                cov_type = po.get("coverage_type", "")
                # Append coverage type after carrier name (e.g., "Kinsale — Property")
                if _no_names:
                    carrier_display = str(cov_type or "").strip() or _lines_written_by(data, carrier_name) or "Policy"
                elif cov_type:
                    carrier_display = f"{carrier_name} — {cov_type}"
                else:
                    carrier_display = carrier_name
                rows.append([carrier_display, po.get("terms", ""), po.get("mep", "")])
            create_styled_table(doc, headers, rows, col_widths=[2.8, 2.7, 2.0],
                               header_size=10, body_size=9,
                               col_alignments={2: WD_ALIGN_PARAGRAPH.CENTER})
        else:
            add_formatted_paragraph(doc, "Payment terms to be confirmed upon binding.", size=11)
    else:
        add_formatted_paragraph(doc, "Payment terms to be confirmed upon binding.", size=11)
    
    # Earned premium / cancellation disclaimer - small font, bold, red
    _add_earned_premium_disclaimer(doc)


def generate_subjectivities(doc, data):
    """Section 5: Binding Subjectivities"""
    add_page_break(doc)
    add_section_header(doc, "Binding Subjectivities")
    
    add_formatted_paragraph(doc, "The following items are required prior to or as a condition of binding:",
                           size=11, space_after=8)
    
    coverages = data.get("coverages", {})
    coverage_names = {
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
        "excess_liquor_liability": "Excess Liquor Liability",
        "excess_liability": "Excess Liability",
        "excess": "Excess Liability",
        "workers_comp": "Workers Compensation",
        "workers_compensation": "Workers Compensation",
        "workers_compensation_alt_1": "Workers Comp (Option 2)",
        "commercial_auto": "Commercial Auto",
        "terrorism": "Terrorism / TRIA",
        "cyber": "Cyber Liability",
        "cyber_alt_1": "Cyber (Option 2)",
        "epli": "Employment Practices Liability",
        "crime": "Crime",
        "flood": "Flood",
        "wind": "Wind / Named Storm",
        "inland_marine": "Inland Marine",
        "equipment_breakdown": "Equipment Breakdown",
        "liquor_liability": "Liquor Liability",
        "innkeepers_liability": "Innkeepers Liability",
        "environmental": "Environmental / Pollution",
        "workplace_violence": "Workplace Violence",
        "garage_keepers": "Garage Keepers",
        "enviro_pack": "Enviro Pack",
        "wind_deductible_buydown": "Wind Deductible Buy Down",
        "earthquake": "Earthquake",
        "pollution": "Pollution Liability",
        "abuse_molestation": "Sexual Abuse & Molestation",
        "active_assailant": "Active Assailant",
        "deductible_buydown": "Deductible Buy Down",
    }
    # Dynamically relabel secondary GL quotes by carrier (see _gl_alt_label).
    if "general_liability_alt_1" in coverages:
        coverage_names["general_liability_alt_1"] = _gl_alt_label(coverages, "general_liability_alt_1", 2)
    if "general_liability_alt_2" in coverages:
        coverage_names["general_liability_alt_2"] = _gl_alt_label(coverages, "general_liability_alt_2", 3)
    for _pa_key, _pa_n in (("property_alt_1", 2), ("property_alt_2", 3)):
        if _pa_key in coverages:
            coverage_names[_pa_key] = _alt_label(coverages, _pa_key, "Property", _pa_n)
    coverage_names = _name_every_quote(coverages, coverage_names)   # 4th property quote, 2nd liquor quote ...

    # Clean-up (subjectivity_rules.py): PartnerRe umbrella and Starr property broker-only items
    # never print and PartnerRe paperwork is due in 5 days (Stefan, Oct 28 2026); on every carrier
    # the surplus lines licensee warranty and "quotes are valid for 30 days" never print (Nov 24 2026).
    try:
        from subjectivity_rules import clean_items as _clean_subj, _text as _subj_text
    except Exception:
        _clean_subj, _subj_text = None, None
    has_subjectivities = False
    for key, display_name in coverage_names.items():
        cov = coverages.get(key)
        subs = cov.get("subjectivities") if isinstance(cov, dict) else None
        if isinstance(subs, (str, dict)):
            subs = [subs]
        # A StarStone umbrella always carries its application answers (starstone_umbrella.py,
        # Dec 22 2026); the extraction pass adds them, this covers a line that never saw it.
        if isinstance(cov, dict):
            try:
                from starstone_umbrella import standing_subjectivities as _ss_standing
                subs = _ss_standing(key, cov, list(subs or []))
            except Exception as _ss_err:
                logger.warning(f"StarStone answers skipped for {key} (non-fatal): {_ss_err}")
        if subs and _clean_subj:
            try:
                subs, _rm, _ch = _clean_subj(key, cov, list(subs))
            except Exception as _subj_err:
                logger.warning(f"Subjectivity rules failed for {key} (non-fatal): {_subj_err}")
        lines = []
        for subj in (subs or []):
            txt = (_subj_text(subj) if (_subj_text and isinstance(subj, dict)) else str(subj or "")).strip()
            if txt:
                lines.append(txt)
        if lines:
            has_subjectivities = True
            # Add carrier info with the coverage name
            carrier = "" if carrier_names.active() else _clean_carrier_name(cov.get("carrier", ""))
            header_text = f"{display_name} — {carrier}" if carrier else display_name
            add_subsection_header(doc, header_text)
            for txt in lines:
                add_formatted_paragraph(doc, f"☐  {txt}", size=10, space_after=3)
    
    if not has_subjectivities:
        add_formatted_paragraph(doc, "No subjectivities noted. Please confirm with carrier.", size=11)


# _proper_case(text) — the name/text re-caser used by the named insureds, information
# summary and schedule of locations renderers — is defined with the other text
# normalisers just above _sanitize_for_render (search "def _proper_case").


def _is_sponsor_name(name, data):
    """True for an umbrella program's sponsor (Paramount Real Estate Group, Inc. on Great Point
    member quotes) - the master-policy holder, never one of the client's named insureds
    (Stefan, Oct 20 2026). See program_sponsor.py."""
    try:
        from program_sponsor import is_program_sponsor
    except Exception:
        return False
    nm = name.get("name", "") if isinstance(name, dict) else name
    return bool(nm) and is_program_sponsor(nm, (data or {}).get("program_sponsors") or [])


def generate_named_insureds(doc, data):
    """Section 6: Named Insureds"""
    add_page_break(doc)
    add_section_header(doc, "Named Insureds")
    
    # Deduplicate named insureds case-insensitively and apply proper case
    raw_named = data.get("named_insureds", [])
    seen = set()
    named = []
    
    # Hotel brand names that should NOT appear in named insured entries
    # (GPT sometimes concatenates brand names from quotes into named insured DBA fields)
    _brand_keywords = {"marriott", "hilton", "ihg", "wyndham", "best western", "choice",
                       "hampton inn", "hampton", "holiday inn", "holiday inn express",
                       "candlewood", "towneplace", "staybridge", "springhill",
                       "comfort inn", "comfort suites", "quality inn", "sleep inn",
                       "la quinta", "days inn", "super 8", "ramada", "baymont",
                       "microtel", "wingate", "hawthorn", "home2", "tru by hilton",
                       "embassy suites", "doubletree", "hyatt", "radisson", "crowne plaza"}
    
    def _sanitize_named_insured(name_str):
        """Remove hotel brand names that GPT may have concatenated into named insured."""
        if not name_str:
            return name_str
        # If the name contains multiple brand keywords, it's likely a GPT hallucination
        name_lower = name_str.lower()
        brand_count = sum(1 for b in _brand_keywords if b in name_lower)
        if brand_count >= 2:
            # Strip everything after the first DBA + entity name
            import re
            # Try to find "LLC DBA <brand>" and keep just the LLC part
            m = re.match(r'^(.+?\b(?:LLC|LP|LLP|Inc|Corp)\b)\s*(?:DBA\s+.+)?$', name_str, re.IGNORECASE)
            if m:
                return m.group(1).strip()
        return name_str
    
    for ni in raw_named:
        if isinstance(ni, dict):
            ni_name = ni.get("name", "")
            ni_dba = ni.get("dba", "")
        else:
            ni_name = str(ni)
            ni_dba = ""
        if _is_sponsor_name(ni_name, data):
            continue
        # Sanitize: remove hallucinated brand concatenations
        ni_name = _sanitize_named_insured(ni_name)
        if ni_dba:
            ni_dba = _sanitize_named_insured(ni_dba)
        key = ni_name.strip().upper()
        if key and key not in seen:
            seen.add(key)
            display = _proper_case(ni_name)
            if ni_dba:
                display += f" DBA {_proper_case(ni_dba)}"
            named.append(display)
    
    # Also check if DBA is available from client_info and append to first named insured
    ci = data.get("client_info", {})
    ci_dba = ci.get("dba", "")
    if named and ci_dba and "DBA" not in named[0].upper():
        named[0] = f"{named[0]} DBA {_proper_case(ci_dba)}"

    # --- Supplement Named Insureds BEFORE rendering the table. ---
    # Pull corporate entities from (a) each liability-quote's named_insured
    # /additional_named_insureds lists, and (b) the SOV's corporate_name column.
    # This ensures all carrier-recognized insured LLCs make it into Table 6,
    # instead of being orphaned into a later "supplementation" block that the
    # primary table never saw.
    _corp_suffix_re = None
    try:
        import re as _re_corp
        _corp_suffix_re = _re_corp.compile(
            r'\b(LLC|L\.L\.C\.?|L\.?P\.?|LLP|Inc\.?|Incorporated|Corp\.?|Corporation|'
            r'Ltd\.?|Limited|Co\.?|Company|PLLC|PC|P\.C\.?|Trust|Partnership)\b',
            _re_corp.IGNORECASE)
    except Exception:
        _corp_suffix_re = None

    def _has_corp_suffix(nm):
        if not nm:
            return False
        return bool(_corp_suffix_re and _corp_suffix_re.search(nm))

    def _ni_norm(s):
        """Normalize a named-insured string for dedup: strip punctuation,
        collapse whitespace, uppercase, drop common legal-suffix punctuation."""
        if not s:
            return ""
        import re as _re_norm
        t = _re_norm.sub(r'[.,\'"&]+', ' ', str(s).upper())
        t = _re_norm.sub(r'\s+', ' ', t).strip()
        return t

    # Re-seed `seen` with normalized keys so existing entries dedup against
    # near-matches that differ only by punctuation/whitespace.
    seen = {_ni_norm(n) for n in named}

    def _try_add_entity(entity_name, entity_dba=""):
        """Add entity to `named` if it has a corp suffix and isn't already present."""
        entity_name = _sanitize_named_insured((entity_name or "").strip())
        if not entity_name or not _has_corp_suffix(entity_name):
            return
        if _is_sponsor_name(entity_name, data):
            return
        key = _ni_norm(entity_name)
        if not key:
            return
        for existing_key in seen:
            if key == existing_key or key in existing_key or existing_key in key:
                return
        seen.add(key)
        display = _proper_case(entity_name)
        entity_dba = (entity_dba or "").strip()
        if entity_dba:
            display += f" DBA {_proper_case(entity_dba)}"
        named.append(display)

    # (a) Liability quotes: named_insured, additional_named_insureds
    _liab_keys = ("general_liability", "general_liability_alt_1", "general_liability_alt_2",
                  "umbrella", "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4",
                  "crime", "workers_comp", "workers_compensation", "commercial_auto",
                  "epli", "cyber", "liquor_liability", "excess_liquor_liability", "innkeepers_liability")
    _coverages_for_ni = data.get("coverages", {}) or {}
    for _lk in _liab_keys:
        _cov = _coverages_for_ni.get(_lk)
        if not isinstance(_cov, dict):
            continue
        # Primary named insured on the coverage
        _try_add_entity(_cov.get("named_insured", ""))
        for _ani in (_cov.get("additional_named_insureds", []) or []):
            if isinstance(_ani, dict):
                _try_add_entity(_ani.get("name", ""), _ani.get("dba", ""))
            elif isinstance(_ani, str):
                _try_add_entity(_ani)
        # Some carriers list LLCs on schedule_of_classes brand_dba/entity fields
        for _entry in (_cov.get("schedule_of_classes", []) or []):
            if isinstance(_entry, dict):
                for _ef in ("corporate_name", "named_insured", "entity", "insured_name"):
                    if _entry.get(_ef):
                        _try_add_entity(_entry.get(_ef))

    # (b) SOV corporate_name column (already filtered to corp suffixes by parser)
    sov_data_ni_pre = data.get("sov_data")
    if sov_data_ni_pre and sov_data_ni_pre.get("locations"):
        for _sov_loc in sov_data_ni_pre["locations"]:
            _try_add_entity(
                (_sov_loc.get("corporate_name") or _sov_loc.get("client_name") or "").strip(),
                (_sov_loc.get("dba") or _sov_loc.get("hotel_flag") or "").strip()
            )

    if named:
        headers = ["#", "Named Insured"]
        rows = [[str(i), ni] for i, ni in enumerate(named, 1)]
        create_styled_table(doc, headers, rows, col_widths=[0.5, 7.0],
                           header_size=10, body_size=10)
    else:
        ni_text = _proper_case(ci.get("named_insured", "TBD"))
        if ci_dba:
            ni_text += f" DBA {_proper_case(ci_dba)}"
        headers = ["#", "Named Insured"]
        rows = [["1", ni_text]]
        create_styled_table(doc, headers, rows, col_widths=[0.5, 7.0],
                           header_size=10, body_size=10)
    
    # Additional Named Insureds - only show if there are entries NOT already in named_insureds
    # Since the web pipeline merges additional_named_insureds into named_insureds,
    # this section is typically empty. Only render if there are truly new entries.
    addl_named = data.get("additional_named_insureds", [])
    if addl_named:
        # Check if any additional named insureds are NOT already in the named list
        named_upper = {n.strip().upper() for n in named}
        new_addl = []
        for ani in addl_named:
            if isinstance(ani, dict):
                name = ani.get("name", "")
                dba = ani.get("dba", "")
                display = f"{name} DBA {dba}" if dba else name
            else:
                display = str(ani)
            if _is_sponsor_name(ani, data):
                continue
            # Check if this entity is already in the named insureds table
            display_upper = display.strip().upper()
            # Also check partial matches (name without DBA)
            name_only = (ani.get("name", "") if isinstance(ani, dict) else str(ani)).strip().upper()
            already_present = False
            for existing in named_upper:
                if name_only and (name_only in existing or existing in name_only):
                    already_present = True
                    break
                if display_upper and (display_upper in existing or existing in display_upper):
                    already_present = True
                    break
            if not already_present:
                new_addl.append(display)
        if new_addl:
            add_subsection_header(doc, "Additional Named Insureds")
            headers = ["#", "Additional Named Insured"]
            rows = [[str(i), d] for i, d in enumerate(new_addl, 1)]
            create_styled_table(doc, headers, rows, col_widths=[0.5, 7.0],
                               header_size=10, body_size=10)
    
    # Additional Insureds
    addl_insureds = [a for a in (data.get("additional_insureds", []) or [])
                     if not _is_sponsor_name(a, data)]
    if addl_insureds:
        add_subsection_header(doc, "Additional Insureds")
        headers = ["#", "Additional Insured", "Relationship"]
        rows = []
        for ai in addl_insureds:
            i = len(rows) + 1
            if isinstance(ai, dict):
                rows.append([str(i), ai.get("name", ""), ai.get("relationship", "")])
            else:
                rows.append([str(i), str(ai), ""])
        create_styled_table(doc, headers, rows, col_widths=[0.5, 4.5, 2.5],
                           header_size=10, body_size=10)
    
    # Scan ALL coverages for additional named insureds not already shown
    # This catches per-coverage ANI lists (GL, Crime, Umbrella, etc.)
    coverages = data.get("coverages", {})
    _all_shown_names = set()
    for n in named:
        _all_shown_names.add(n.strip().upper())
    for n in (new_addl if 'new_addl' in dir() else []):
        _all_shown_names.add(n.strip().upper())
    for ai in addl_insureds:
        if isinstance(ai, dict):
            _all_shown_names.add((ai.get("name", "") or "").strip().upper())
        else:
            _all_shown_names.add(str(ai).strip().upper())

    # (SOV corporate_name supplementation was moved up before the Named Insureds
    # table render so all SOV-derived LLCs appear in Table 6. See the
    # `_try_add_entity` block above.)

    _coverage_ani_rows = []
    _coverage_display_names = {
        "general_liability": "General Liability",
        "crime": "Crime",
        "umbrella": "Umbrella / Excess",
        "workers_comp": "Workers Compensation",
        "workers_compensation": "Workers Compensation",
        "commercial_auto": "Commercial Auto",
        "cyber": "Cyber",
        "epli": "EPLI",
    }
    sov_locs = (data.get("sov_data") or {}).get("locations", []) if data.get("sov_data") else []

    for cov_key, cov_data in coverages.items():
        if not isinstance(cov_data, dict):
            continue
        cov_ani = cov_data.get("additional_named_insureds", []) or []
        if not cov_ani:
            cov_ani = cov_data.get("additional_insureds", []) or []
        if not cov_ani:
            cov_ani = cov_data.get("named_insureds", []) or []
        for ani in cov_ani:
            if isinstance(ani, dict):
                ani_name = ani.get("name", "") or ani.get("insured", "") or ""
                ani_loc = ani.get("location", "") or ani.get("hotel", "") or ""
            else:
                ani_name = str(ani)
                ani_loc = ""
            if not ani_name.strip():
                continue
            if _is_sponsor_name(ani_name, data):
                continue
            if ani_name.strip().upper() in _all_shown_names:
                continue
            _all_shown_names.add(ani_name.strip().upper())
            if not ani_loc and sov_locs:
                ani_lower = ani_name.lower()
                for sov_loc in sov_locs:
                    dba = (sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "") or "").lower()
                    corp = (sov_loc.get("corporate_name", "") or "").lower()
                    if dba and dba in ani_lower:
                        ani_loc = f"{sov_loc.get('address', '')}, {sov_loc.get('city', '')}, {sov_loc.get('state', '')}"
                        break
                    elif corp and corp in ani_lower:
                        ani_loc = f"{sov_loc.get('address', '')}, {sov_loc.get('city', '')}, {sov_loc.get('state', '')}"
                        break
            cov_display = _coverage_display_names.get(cov_key, cov_key.replace("_", " ").title())
            _coverage_ani_rows.append([ani_name, ani_loc, cov_display])

    if _coverage_ani_rows:
        add_subsection_header(doc, "Additional Named Insureds by Coverage")
        headers = ["#", "Named Insured", "Location / Hotel", "Coverage"]
        rows = [[str(i), r[0], r[1], r[2]] for i, r in enumerate(_coverage_ani_rows, 1)]
        create_styled_table(doc, headers, rows, col_widths=[0.4, 2.8, 2.8, 1.5],
                           header_size=9, body_size=8)

    # Note box
    add_formatted_paragraph(doc, "", space_before=8)
    add_callout_box(doc, "Note: Additional named insureds may be added as required by franchise agreements or management contracts.")

    # Additional Interests
    interests = data.get("additional_interests", [])
    if interests:
        add_subsection_header(doc, "Additional Interests")
        headers = ["Type", "Name & Address", "Description"]
        rows = []
        for ai in interests:
            if isinstance(ai, dict):
                rows.append([ai.get("type", ""), ai.get("name_address", ""), ai.get("description", "")])
            else:
                rows.append(["", str(ai), ""])
        create_styled_table(doc, headers, rows, col_widths=[1.5, 3.5, 2.5])


# ── Information Summary: total sales and liquor exposure ───────────────────────────────────────
# Downtown Ocala LLC, Dec 21 2026 (Southlake package). The summary printed Total Sales / Exposure
# $8,150,000 and Liquor Liability Exposure $2,500,000. The quote rates:
#     45193 Hotels and Motels           5,200,000   8.987    $46,731
#     16916 Restaurants                 1,250,000  10.988    $13,735   (premises / operations)
#     16916 Restaurants                 1,250,000   0.621       $776   (products / completed ops)
#     58177 Hotels/Motels (liquor)        450,000              $6,096   (liquor liability schedule)
# The restaurant sales were added twice (the same $1,250,000 is rated on two lines), the $450,000
# of liquor receipts was added to sales although it is part of the restaurant's sales, and the
# liquor figure was the restaurant sales (any class with "restaurant" in its name, twice) and
# not the liquor class, whose description is just "Hotels/Motels". Right: $6,450,000 and $450,000.
_SALES_GL_KEYS = ("general_liability", "general_liability_alt_1", "general_liability_alt_2")
_LIQUOR_CLASS_WORDS = ("liquor", "restaurant", "tavern", "bar", "lounge")


def _class_exposure(entry):
    exposure = entry.get("exposure", "")
    if isinstance(exposure, bool):
        return 0
    if isinstance(exposure, (int, float)):
        return exposure
    if isinstance(exposure, str):
        cleaned = re.sub(r"[^\d.]", "", exposure.replace(",", ""))
        if cleaned:
            try:
                return float(cleaned)
            except ValueError:
                return 0
    return 0


def _is_liquor_class(entry):
    """A liquor liability rating class: ISO liquor class codes 58161-58168 and the carriers'
    5817x codes (Southlake 58177, 58173), or a classification that says liquor."""
    code = re.sub(r"\D", "", str(entry.get("class_code", "") or ""))
    return code[:4] in ("5816", "5817") or "liquor" in str(entry.get("classification", "") or "").lower()


def _sales_and_liquor_exposure(coverages):
    """(total sales, liquor exposure) for the Information Summary.

    Total sales, per GL policy: the carrier's own total_sales when the quote states one, else
    the class exposures added up. A class rated twice on the same sales (same code, same
    place, same exposure: the premises/operations line and the products line) counts once,
    and a liquor liability class is left out (liquor receipts are part of the sales).

    Liquor exposure: the exposure of the liquor liability classes, on the GL schedule or on a
    Liquor Liability line of its own. Only when the quotes carry no such class does the older
    reading apply: the sales of the restaurant, bar, tavern and lounge classes."""
    coverages = coverages if isinstance(coverages, dict) else {}
    total_sales = 0
    liquor_true, liquor_legacy = 0, 0
    seen_liquor = set()

    def _place(e):
        return re.sub(r"[^a-z0-9]", "", str(e.get("location") or e.get("address") or "").lower())

    def _add_liquor(e):
        nonlocal liquor_true
        val = _class_exposure(e)
        key = (re.sub(r"\D", "", str(e.get("class_code", "") or "")), _place(e), round(val, 2))
        if val > 0 and key not in seen_liquor:
            seen_liquor.add(key)
            liquor_true += val

    for _k in _SALES_GL_KEYS:
        _c = coverages.get(_k)
        if not (isinstance(_c, dict) and _c.get("carrier")):
            continue
        gl_classes = _c.get("schedule_of_classes", []) or []
        _has_class_codes = any(isinstance(e, dict) and e.get("class_code") for e in gl_classes)
        _this_policy_total = 0
        _seen = {}
        for entry in gl_classes:
            if not isinstance(entry, dict):
                continue
            if _has_class_codes and not entry.get("class_code"):
                continue  # Skip location-based entries when class codes exist
            exp_val = _class_exposure(entry)
            class_code = str(entry.get("class_code", "") or "")
            if _is_liquor_class(entry):
                _add_liquor(entry)
                continue
            if class_code and exp_val > 0:
                key = (class_code, _place(entry), round(exp_val, 2))
                rate = str(entry.get("rate", "") or "").strip()
                if key in _seen and (key[1] or _seen[key] != rate):
                    continue      # the same sales rated on a second line
                _seen.setdefault(key, rate)
            _this_policy_total += exp_val
            classification = (entry.get("classification", "") or "").lower()
            if class_code == "16910" or any(lk in classification for lk in _LIQUOR_CLASS_WORDS):
                liquor_legacy += exp_val
        # Per policy: prefer carrier-reported total_sales (authoritative)
        # over the summed per-class exposures.
        _auth = _c.get("total_sales", "")
        _auth_val = _parse_currency(str(_auth)) if _auth else 0
        if _auth_val and _auth_val > 0:
            total_sales += _auth_val
        else:
            total_sales += _this_policy_total

    for _k, _c in coverages.items():
        if isinstance(_c, dict) and re.fullmatch(r"liquor_liability(?:_alt_\d+)?", str(_k)):
            for entry in _c.get("schedule_of_classes", []) or []:
                if isinstance(entry, dict):
                    _add_liquor(entry)

    return total_sales, (liquor_true if liquor_true > 0 else liquor_legacy)


def generate_information_summary(doc, data):
    """Section 7: Information Summary"""
    add_page_break(doc)
    add_section_header(doc, "Information Summary")
    
    ci = data.get("client_info", {})
    
    headers = ["Item", "Details"]
    # Expiration Date is always Effective Date + 1 year (standard annual term).
    # Do NOT use any carrier-extracted expiration (individual quotes can carry odd dates,
    # e.g. 07/01/2027 instead of the program term end 06/30/2027).
    _eff_raw = (ci.get("effective_date", "") or "").strip()
    _exp_display = (ci.get("expiration_date", "") or "").strip()
    if _eff_raw:
        for _f in ("%B %d, %Y", "%b %d, %Y", "%m/%d/%Y", "%m-%d-%Y", "%Y-%m-%d", "%m/%d/%y", "%m-%d-%y"):
            try:
                _ed = datetime.datetime.strptime(_eff_raw, _f)
                try:
                    _xd = _ed.replace(year=_ed.year + 1)
                except ValueError:
                    _xd = _ed.replace(year=_ed.year + 1, day=_ed.day - 1)  # Feb 29 -> Feb 28
                _exp_display = _xd.strftime("%B %d, %Y")
                break
            except (ValueError, TypeError):
                continue
    rows = [
        ["First Named Insured", ci.get("named_insured", "")],
        ["Mailing Address", ci.get("address", "")],
        ["Effective Date", ci.get("effective_date", "")],
        ["Expiration Date", _exp_display],
    ]
    if ci.get("dba"):
        rows.insert(1, ["DBA", _proper_case(ci["dba"])])
    
    # Total Sales and Liquor Exposure across ALL GL variants (primary + alt_1 + alt_2), so
    # split-panel placements (e.g. Southlake + Cincinnati) roll up to one figure.
    # See _sales_and_liquor_exposure for what counts.
    coverages = data.get("coverages", {})
    gl_cov = coverages.get("general_liability", {})
    designated_premises = gl_cov.get("designated_premises", []) if isinstance(gl_cov, dict) else []
    total_sales, liquor_exposure = _sales_and_liquor_exposure(coverages)
    if total_sales > 0:
        rows.append(["Total Sales / Exposure", fmt_currency(total_sales)])
    if liquor_exposure > 0:
        rows.append(["Liquor Liability Exposure", fmt_currency(liquor_exposure)])

    # Add number of locations with property/liability breakdown
    # Count UNIQUE addresses using composite key (addr|city|state) — 1 address with 4 buildings = 1 location
    sov_data = data.get("sov_data")
    sov_locs = sov_data.get("locations", []) if sov_data else []
    
    # Helper to build composite key for dedup
    # State name -> abbreviation map for _loc_key normalization
    _state_abbrevs = {
        "ALABAMA": "AL", "ALASKA": "AK", "ARIZONA": "AZ", "ARKANSAS": "AR",
        "CALIFORNIA": "CA", "COLORADO": "CO", "CONNECTICUT": "CT", "DELAWARE": "DE",
        "FLORIDA": "FL", "GEORGIA": "GA", "HAWAII": "HI", "IDAHO": "ID",
        "ILLINOIS": "IL", "INDIANA": "IN", "IOWA": "IA", "KANSAS": "KS",
        "KENTUCKY": "KY", "LOUISIANA": "LA", "MAINE": "ME", "MARYLAND": "MD",
        "MASSACHUSETTS": "MA", "MICHIGAN": "MI", "MINNESOTA": "MN", "MISSISSIPPI": "MS",
        "MISSOURI": "MO", "MONTANA": "MT", "NEBRASKA": "NE", "NEVADA": "NV",
        "NEW HAMPSHIRE": "NH", "NEW JERSEY": "NJ", "NEW MEXICO": "NM", "NEW YORK": "NY",
        "NORTH CAROLINA": "NC", "NORTH DAKOTA": "ND", "OHIO": "OH", "OKLAHOMA": "OK",
        "OREGON": "OR", "PENNSYLVANIA": "PA", "RHODE ISLAND": "RI",
        "SOUTH CAROLINA": "SC", "SOUTH DAKOTA": "SD", "TENNESSEE": "TN", "TEXAS": "TX",
        "UTAH": "UT", "VERMONT": "VT", "VIRGINIA": "VA", "WASHINGTON": "WA",
        "WEST VIRGINIA": "WV", "WISCONSIN": "WI", "WYOMING": "WY",
        "DISTRICT OF COLUMBIA": "DC",
    }
    def _normalize_state(s):
        s = str(s or "").strip().upper()
        return _state_abbrevs.get(s, s)

    def _loc_key(loc):
        return (_normalize_addr(loc.get("address", "")) + "|" +
                _normalize_city(loc.get("city", "")) + "|" +
                _normalize_state(loc.get("state", "")))
    
    # Property locations: unique by composite key.
    # Count only locations actually covered by property — i.e., entries with
    # TIV > 0 in the property quote's schedule_of_values. This prevents
    # liability-only locations (added to the unified locations list for GL
    # coverage) from inflating the property count.
    _prop_unique_keys = set()
    _prop_quote_keys = set()
    if sov_locs:
        for loc in sov_locs:
            key = _loc_key(loc)
            if key != "||":
                _prop_unique_keys.add(key)
    prop_loc_count = len(_prop_unique_keys) if _prop_unique_keys else 0
    if not prop_loc_count and coverages.get("property"):
        _prop_cov = coverages["property"]
        # Prefer counting non-zero TIV rows in the property's own SOV
        _prop_sov_quote = _prop_cov.get("schedule_of_values", []) or []
        # Filter to dict entries with non-zero TIV. GPT sometimes returns
        # schedule_of_values rows as bare strings (e.g., when only an address
        # was captured); skip those rather than crashing on .get().
        _prop_sov_nonzero = [
            s for s in _prop_sov_quote
            if isinstance(s, dict) and _parse_currency(s.get("tiv", 0)) > 1
        ]
        if _prop_sov_nonzero:
            # Count unique ADDRESSES, not rows — HotelBound schedules list one row per
            # building, so two buildings at one hotel must count as one location.
            import re as _re_sovk
            _sov_addr_keys = set()
            for s in _prop_sov_nonzero:
                _a = (s.get("address") or s.get("location") or "")
                _a = _re_sovk.sub(r"^\s*\d+(?:-\d+)?\s*:\s*", "", str(_a))
                _parts = [p.strip() for p in _a.split(",")]
                _k = (_normalize_addr(_parts[0]) + "|" + _normalize_city(_parts[1] if len(_parts) > 1 else "")) if _parts and _parts[0] else ""
                _sov_addr_keys.add(_k or f"row{len(_sov_addr_keys)}")
            # Hotels on a separate property policy (property_alt_*) are property locations too
            for _ak, _acov, _aaddrs in _separate_property_policies(coverages):
                for _st, _ct, _sa in _aaddrs:
                    _sov_addr_keys.add(_st + "|" + _ct)
            prop_loc_count = len(_sov_addr_keys)
            # The same addresses anchor the account total below (WG Hotel, Nov 24 2026: the
            # total came from the GL list alone, so a hotel on the property schedule but not
            # on the GL quote was not counted: 6 locations reported for 7 addresses).
            _prop_quote_keys = {_k + "|" for _k in _sov_addr_keys if not _k.startswith("row")}
        else:
            # Fall back to num_locations only when no SOV breakdown exists
            prop_loc_count = int(_prop_cov.get("num_locations", 0) or 0)
            # Single-property quotes with a TIV but no breakdown count as 1
            if prop_loc_count == 0 and _parse_currency(_prop_cov.get("tiv", 0)) > 0:
                prop_loc_count = 1

    # Patch AA: an SOV upload does NOT mean property coverage exists. On
    # liability-only accounts (GL + umbrella quoted, no property placement),
    # the SOV locations must not be reported as Property Locations.
    _has_property_cov_summary = any(
        isinstance(coverages.get(_pk), dict) and str(coverages.get(_pk, {}).get("carrier") or "").strip()
        for _pk in ("property", "excess_property", "excess_property_2")
    )
    if not _has_property_cov_summary:
        prop_loc_count = 0

    # Count liability locations from schedule_of_classes (skip non-physical entries)
    _skip_gl_classes = {"hired auto", "non-owned auto", "loss control", "package store",
                        "category vi", "liquor", "sundry", "flat"}
    gl_loc_keys = set()
    # Also count unique location IDENTIFIERS (e.g., "Primary", "location#3") as reliable GL count
    _gl_loc_ids = set()
    if isinstance(gl_cov, dict):
        for entry in gl_cov.get("schedule_of_classes", []):
            if isinstance(entry, dict):
                classification = (entry.get("classification", "") or "").lower()
                if any(skip in classification for skip in _skip_gl_classes):
                    continue
                # Track unique location IDs (even if not real addresses). "location#4" and
                # "Location #4" are one location: the class schedule and the liquor schedule
                # of one quote write it both ways.
                loc_id = (entry.get("location", "") or "").strip().lower()
                if loc_id and loc_id not in ("", "n/a", "all", "various"):
                    _gl_loc_ids.add(_gl_location_id(loc_id))
                addr = entry.get("address", "")
                if addr and addr.strip() and len(addr.strip()) > 5:
                    # Only use address if it looks like a real street address (not "Primary" or "location#3")
                    import re as _re2
                    # Real addresses contain numbers and letters (e.g., "5370 Clearwater Court")
                    if _re2.search(r'\d+\s+\w+', addr):
                        parts = [p.strip() for p in addr.split(",")]
                        street = parts[0] if parts else addr
                        city = ""
                        state = ""
                        if len(parts) >= 3:
                            city = parts[1]
                            st_m = _re2.match(r'([A-Z]{2})\s*\d*', parts[2].strip().upper())
                            if st_m: state = st_m.group(1)
                        elif len(parts) == 2:
                            st_m = _re2.match(r'([A-Z]{2})\s*\d*', parts[1].strip().upper())
                            if st_m:
                                state = st_m.group(1)
                            else:
                                city = parts[1]
                        key = (_normalize_addr(street) + "|" + _normalize_city(city) + "|" + state.strip().upper())
                        if key != "||":
                            gl_loc_keys.add(key)
    # Use GL location IDs count if it's higher than address-matched count (more reliable when addresses aren't extracted)
    liab_loc_count = max(
        len(gl_loc_keys) if gl_loc_keys else 0,
        len(_gl_loc_ids) if _gl_loc_ids else 0,
        len(designated_premises) if designated_premises else 0,
        int(gl_cov.get("num_locations", 0) or 0) if isinstance(gl_cov, dict) else 0
    )
    # If designated_premises covers >=50% of property locations, GL likely covers all
    if designated_premises and prop_loc_count > 0 and len(designated_premises) >= prop_loc_count * 0.5:
        liab_loc_count = max(liab_loc_count, prop_loc_count)
    # The GL quote's own Schedule of Locations, read from the quote, is the count.
    _gl_sched_rows = _gl_premises_schedule(gl_cov)
    if _gl_sched_rows:
        liab_loc_count = len(_gl_sched_rows)
    
    # Calculate UNIQUE total location count
    # When SOV is available, it is the AUTHORITATIVE source for location count
    # Only supplement with GL locations that are genuinely new (not already in SOV)
    all_unique_keys = set()
    # Add property keys (from the SOV, else from the property quote's own schedule)
    all_unique_keys.update(_prop_unique_keys or _prop_quote_keys)
    # Add liability keys ONLY if they don't fuzzy-match existing property keys
    for gl_key in gl_loc_keys:
        gl_parts = gl_key.split("|")
        already_matched = False
        for existing_key in all_unique_keys:
            ex_parts = existing_key.split("|")
            if len(gl_parts) == 3 and len(ex_parts) == 3:
                state_ok = (not gl_parts[2] or not ex_parts[2] or _normalize_state(gl_parts[2]) == _normalize_state(ex_parts[2]))
                if state_ok and _fuzzy_addr_match(gl_parts[0], ex_parts[0]):
                    already_matched = True
                    break
        if not already_matched:
            all_unique_keys.add(gl_key)
    # NOTE: Do NOT add raw GPT-extracted locations to the count.
    # GPT often extracts mailing addresses, carrier addresses, and other non-physical
    # addresses that inflate the location count. SOV + GL schedule are authoritative.
    # When GL uses location identifiers (Primary, location#3) instead of addresses,
    # the GL location ID count is more reliable than gl_loc_keys (address-based count).
    # Use the higher of: merged address count OR GL unique location IDs count
    # (since some GL-only locations may not have matched addresses)
    _merged_addr_count = len(all_unique_keys) if all_unique_keys else 0
    _gl_id_count = len(_gl_loc_ids) if _gl_loc_ids else 0
    # If GL IDs suggest more locations than we found by address matching, use GL count
    # because the extra GL locations may have location references instead of parseable addresses
    # Anchor the total on RESOLVED physical premises (SOV/property + any real GL street
    # addresses). Soft GL location identifiers (e.g. "Primary", multiple class lines for one
    # premises) must NOT inflate the count: a single-location Berkley quote rated on two class
    # rows previously reported 2 locations. Only genuine GL-only real addresses add to the total.
    # Total = count of DISTINCT physical premises. all_unique_keys already merges property
    # (SOV) addresses with real GL street addresses using fuzzy dedup, so it is the
    # authoritative deduped address count. Anchor on it. Do NOT add _prop_unique_keys and
    # GL addresses separately — with no SOV, _prop_unique_keys is empty and the single
    # location's own address (picked up from the GL schedule) would be double-counted as a
    # phantom "GL-only" premises (Jay VMK: 1 real location reported as 2). Soft GL location
    # identifiers must never inflate the total either (Windhover).
    if _merged_addr_count > 0:
        total_loc_count = max(_merged_addr_count, prop_loc_count)
    elif prop_loc_count > 0:
        # We know the physical location count but resolved no address keys — trust it and
        # ignore soft GL identifiers / liability rating rows.
        total_loc_count = prop_loc_count
    else:
        # GL-only account with no property signal — fall back to the best soft estimate.
        total_loc_count = max(liab_loc_count, _gl_id_count)
    # Invariant: GL cannot apply to more premises than the account actually has.
    if total_loc_count > 0:
        liab_loc_count = min(liab_loc_count, total_loc_count)
    # Final check: total must be at least the property count.
    total_loc_count = max(total_loc_count, prop_loc_count)
    if total_loc_count == 1:
        # Single-location account: one clean row, no property/liability split
        rows.append(["# of Locations", "1"])
    else:
        if total_loc_count > 0:
            rows.append(["Total Number of Locations", str(total_loc_count)])
        if prop_loc_count > 0:
            rows.append(["Property Locations", str(prop_loc_count)])
        if liab_loc_count > 0:
            rows.append(["Liability Locations", str(liab_loc_count)])
    
    # Count location types from SOV/property locations and GL schedule_of_classes
    # Use SOV descriptions and GL classifications for PHYSICAL locations only
    # (skip GL exposure-only classes like Hired Auto, Loss Control, Package Stores)
    hotel_count = 0
    office_count = 0
    lro_count = 0
    vacant_count = 0
    other_types = {}
    seen_loc_addrs = []  # track normalized addresses for fuzzy dedup
    
    def _addr_already_seen(addr):
        """Check if addr fuzzy-matches any already-seen address."""
        for existing in seen_loc_addrs:
            if _fuzzy_addr_match(addr, existing):
                return True
        return False
    
    # Hotel brand keywords for classification
    _hotel_keywords = [
        "hotel", "motel", "inn", "suite", "lodge", "resort", "hampton", "holiday",
        "best western", "marriott", "hilton", "ihg", "wyndham", "choice", "comfort",
        "quality", "candlewood", "towneplace", "springhill", "hyatt", "latitude",
        "fairfield", "courtyard", "residence", "doubletree", "embassy", "homewood",
        "home2", "tru by", "avid", "la quinta", "sonesta", "days inn", "super 8",
        "ramada", "microtel", "wingate", "baymont", "americinn", "country inn",
        "red roof", "econo lodge", "rodeway", "clarion", "cambria", "ascend",
        "sleep inn", "mainstay", "suburban", "woodspring", "extended stay",
        "staybridge", "crowne plaza", "intercontinental", "kimpton", "indigo",
        "even hotel", "atwell", "avid hotel", "candlewood suites",
        "non-franchised", "motor lodge", "simply suites", "select",
    ]

    # First: count from SOV locations (most reliable source for property types)
    if sov_data and sov_data.get("locations"):
        # One SOV location is counted once however many building rows it has. Rows are the same
        # location when they share a location number; without numbers, when the addresses match
        # closely AND the names agree. Two hotels side by side are two locations (Dec 15 2026,
        # Murphco: the Holiday Inn at 2725 Graves Road and the Best Western at 2727 Graves Road
        # were counted as one, "5 Hotel(s), 1 Office(s)" beside 7 locations).
        _sov_seen = []      # (location number, address, city, name)
        for loc in sov_data["locations"]:
            addr = _normalize_addr(loc.get("address", ""))
            _ln = str(loc.get("location_num", "") or "").strip().lstrip("0")
            _lc = str(loc.get("city", "") or "").strip().lower()
            _lname = re.sub(r"[^a-z0-9]", "", str(loc.get("dba", "") or loc.get("name", "") or "").lower())
            _dup = False
            for _sn, _sa, _sc, _sname in _sov_seen:
                if _ln and _sn:
                    _same = (_ln == _sn and (not addr or not _sa or _fuzzy_addr_match(addr, _sa)))
                elif addr and addr == _sa and _lc == _sc:
                    _same = True
                else:
                    _same = bool(addr and _sa and _lc == _sc and _fuzzy_addr_match(addr, _sa)
                                 and (not _lname or not _sname or _lname == _sname))
                if _same:
                    _dup = True
                    break
            if _dup:
                continue
            _sov_seen.append((_ln, addr, _lc, _lname))
            seen_loc_addrs.append(addr)
            # Determine type: check ALL relevant fields (not just first truthy one)
            # Combine all descriptive fields for comprehensive matching
            all_desc_parts = [
                (loc.get("description", "") or "").lower(),
                (loc.get("hotel_flag", "") or "").lower(),
                (loc.get("occupancy", "") or "").lower(),
                (loc.get("dba", "") or "").lower(),
                (loc.get("name", "") or "").lower(),
            ]
            combined_desc = " ".join(all_desc_parts)
            if any(kw in combined_desc for kw in _hotel_keywords):
                hotel_count += 1
            elif "office" in combined_desc or "corporate" in combined_desc:
                office_count += 1
            elif "vacant" in combined_desc or "land" in combined_desc:
                vacant_count += 1
            elif "lessor" in combined_desc or "lro" in combined_desc:
                lro_count += 1
            else:
                # Default: if it has a building value, it's likely a hotel
                bldg = loc.get("building_value", 0) or 0
                if bldg > 0:
                    hotel_count += 1
                else:
                    # In hotel program, default physical locations to hotel
                    hotel_count += 1
    
    # Second: supplement from GL schedule_of_classes (only PHYSICAL location entries)
    # Skip non-location exposure classes
    # Patch AA: when an SOV exists it is AUTHORITATIVE for physical locations —
    # do NOT supplement from GL classes. GPT-extracted GL class rows often carry
    # the MAILING address, which fuzzy-dedup can't match to any SOV location and
    # therefore counts as a phantom extra hotel (Lakeland: "3 Hotel(s)" for 2).
    _skip_classes = {"hired auto", "non-owned auto", "loss control", "package store",
                     "category vi", "liquor", "sundry", "flat"}
    if isinstance(gl_cov, dict) and not (sov_data and sov_data.get("locations")):
        for entry in gl_cov.get("schedule_of_classes", []):
            if isinstance(entry, dict):
                addr = _normalize_addr(entry.get("address", "") or entry.get("location", ""))
                classification = (entry.get("classification", "") or "").lower()
                # Skip non-physical-location exposure classes
                if any(skip in classification for skip in _skip_classes):
                    continue
                if not addr or _addr_already_seen(addr):
                    continue
                seen_loc_addrs.append(addr)
                # Also check brand_dba for hotel identification
                brand_dba = (entry.get("brand_dba", "") or "").lower()
                combined_class = classification + " " + brand_dba
                if any(kw in combined_class for kw in _hotel_keywords):
                    hotel_count += 1
                elif "office" in classification or "building" in classification:
                    office_count += 1
                elif "lessor" in classification or "lro" in classification:
                    lro_count += 1
                elif "vacant" in classification:
                    vacant_count += 1
                elif classification.strip():
                    type_name = classification.split("-")[0].strip().title()
                    other_types[type_name] = other_types.get(type_name, 0) + 1
    
    # Third (no SOV): a hotel on the property quote's own schedule that the GL class schedule
    # does not list is still one of the account's hotels (WG Hotel, Nov 24 2026: the hotel
    # insured here for property only was left out, "6 Hotel(s)" beside 7 locations).
    if hotel_count and not (sov_data and sov_data.get("locations")):
        for _pk in sorted(_prop_quote_keys):
            _pa = _pk.split("|")[0]
            if _pa and not _addr_already_seen(_pa):
                seen_loc_addrs.append(_pa)
                hotel_count += 1

    type_parts = []
    if hotel_count: type_parts.append(f"{hotel_count} Hotel(s)")
    if office_count: type_parts.append(f"{office_count} Office(s)")
    if lro_count: type_parts.append(f"{lro_count} LRO(s)")
    if vacant_count: type_parts.append(f"{vacant_count} Vacant Land")
    for ot in sorted(other_types):
        type_parts.append(f"{other_types[ot]} {ot}")
    if type_parts:
        if total_loc_count == 1 and len(type_parts) == 1:
            # "1 Hotel(s)" -> "Hotel"
            _tp = type_parts[0].split(" ", 1)[-1].replace("(s)", "").strip()
            rows.append(["Location Type", _tp])
        else:
            rows.append(["Location Types", ", ".join(type_parts)])
    
    # Add TIV from SOV or property quote
    # Patch AA: require TIV > 1 — junk values like $1/$2 (from a mis-mapped SOV
    # column) or liability-only SOVs with no property values must not render.
    _tiv_added = False
    if sov_data and (sov_data.get("totals", {}).get("tiv") or 0) > 1:
        rows.append(["Total Insured Value (TIV)", fmt_currency(sov_data["totals"]["tiv"])])
        _tiv_added = True
    elif sov_data and sov_data.get("locations"):
        # Calculate TIV from individual SOV locations
        _total_tiv = sum(loc.get("tiv", 0) or 0 for loc in sov_data["locations"])
        if _total_tiv > 1:
            rows.append(["Total Insured Value (TIV)", fmt_currency(_total_tiv)])
            _tiv_added = True
    if not _tiv_added:
        prop_cov = coverages.get("property", {})
        if isinstance(prop_cov, dict):
            prop_tiv = prop_cov.get("tiv", "")
            # A separate property policy for other hotels (property_alt_*) adds its values
            _sep_tiv = sum(_parse_currency(_c.get("tiv") or 0) for _k, _c, _a in _separate_property_policies(coverages))
            if prop_tiv and _sep_tiv > 0 and _parse_currency(prop_tiv) > 0:
                rows.append(["Total Insured Value (TIV)", fmt_currency(_parse_currency(prop_tiv) + _sep_tiv)])
                _tiv_added = True
            elif prop_tiv:
                rows.append(["Total Insured Value (TIV)", prop_tiv if isinstance(prop_tiv, str) else fmt_currency(prop_tiv)])
                _tiv_added = True
            elif prop_cov.get("limits"):
                # Try to sum building + BPP + BI from property limits
                _prop_total = 0
                for lim in prop_cov["limits"]:
                    if isinstance(lim, dict):
                        lim_val = lim.get("limit", "")
                        if isinstance(lim_val, str):
                            import re as _re2
                            cleaned = _re2.sub(r'[^\d.]', '', lim_val.replace(',', ''))
                            if cleaned:
                                try:
                                    _prop_total += float(cleaned)
                                except ValueError:
                                    pass
                if _prop_total > 0:
                    rows.append(["Total Insured Value (TIV)", fmt_currency(_prop_total)])
    
    # Add Umbrella / Excess total limit
    # Include ALL umbrella/excess layer keys: primary, alt options (used as layers), and explicit layers
    _umbrella_total = 0
    _umbrella_seen_carriers = set()  # Track carriers to avoid double-counting competing options
    _umbrella_keys = [
        "umbrella", "umbrella_alt_1", "umbrella_alt_2", "umbrella_alt_3",
        "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4",
        "excess_liability", "excess",
    ]
    for umb_key in _umbrella_keys:
        umb_cov = coverages.get(umb_key, {})
        if isinstance(umb_cov, dict) and umb_cov.get("carrier"):
            carrier_name = (umb_cov.get("carrier", "") or "").strip().lower()
            # Skip if same carrier already counted (avoid double-counting from alias keys)
            if carrier_name in _umbrella_seen_carriers:
                continue
            _umbrella_seen_carriers.add(carrier_name)
            for lim in umb_cov.get("limits", []):
                if isinstance(lim, dict):
                    desc = (lim.get("description", "") or "").lower()
                    if "occurrence" in desc or "each occurrence" in desc:
                        lim_val = lim.get("limit", "")
                        if isinstance(lim_val, str):
                            import re as _re3
                            cleaned = _re3.sub(r'[^\d.]', '', lim_val.replace(',', ''))
                            if cleaned:
                                try:
                                    _umbrella_total += float(cleaned)
                                except ValueError:
                                    pass
                        elif isinstance(lim_val, (int, float)):
                            _umbrella_total += lim_val
                        break  # Only count each occurrence limit once per layer
    if _umbrella_total > 0:
        rows.append(["Total Umbrella / Excess Limit", fmt_currency(_umbrella_total)])
    
    create_styled_table(doc, headers, rows, col_widths=[2.5, 5.0],
                       header_size=10, body_size=10)
    
    add_formatted_paragraph(doc, "", space_before=8)
    add_callout_box(doc, "The information contained in this proposal is based on data provided by the insured and/or their representatives. HUB International makes no warranty as to the accuracy of this information.")


def _normalize_addr(s):
    """Normalize street address for dedup: uppercase, strip, replace common variants.
    Handles U.S. 51 / US 51 / US-51 / Highway 51 / Hwy 51 all mapping to the same form.
    Also strips trailing zip codes."""
    import re as _re_norm
    s = str(s or "").strip().upper()   # None (JSON null from the model) normalises to ""
    # Remove periods, commas, and dashes ("Burlington - Mount Holly" -> "Burlington Mount Holly")
    s = s.replace(".", "").replace(",", "").replace(" - ", " ").replace("-", " ")
    # Normalize route designators: "U.S. 51" / "US 51" / "US-51" / "US HWY 51" -> "HWY 51"
    # Patch AA: handle "US HWY 92" / "US HIGHWAY 92" too — the digit-anchored rules
    # below don't fire when HWY/HIGHWAY sits between US and the number, so
    # "1008 US Hwy 92 W" (GL quote) never matched "1008 U.S. 92" (SOV) and the
    # location count doubled.
    s = _re_norm.sub(r'\bUS\s+(HIGHWAY|HWY)\b', 'HWY', s)
    s = _re_norm.sub(r'\bUS\s*-?\s*(\d)', r'HWY \1', s)
    s = _re_norm.sub(r'\bU\s*S\s*-?\s*(\d)', r'HWY \1', s)
    # Normalize word-level abbreviations FIRST (before suffix replacements)
    # This handles both directions: "MOUNT" -> "MT", and ensures consistency
    word_replacements = {
        "MOUNT": "MT", "SAINT": "ST", "FORT": "FT",
        "TOWNSHIP": "TWP", "COUNTY": "CTY", "INTERSTATE": "I",
        # Directionals MUST be replaced at word level, not substring level.
        # Substring replacement corrupts compounds: " SOUTH" fires inside
        # " SOUTHWEST" first, producing "SWEST" ("3580 Southwest 38th Ave"
        # vs "3580 SW 38th Ave" then fails dedup and duplicates the location).
        "NORTH": "N", "SOUTH": "S", "EAST": "E", "WEST": "W",
        "NORTHWEST": "NW", "NORTHEAST": "NE",
        "SOUTHWEST": "SW", "SOUTHEAST": "SE",
    }
    words = s.split()
    words = [word_replacements.get(w, w) for w in words]
    s = " ".join(words)
    # Normalize suffix-level replacements
    replacements = {
        " STREET": " ST", " AVENUE": " AVE", " BOULEVARD": " BLVD",
        " DRIVE": " DR", " ROAD": " RD", " LANE": " LN",
        " COURT": " CT", " PLACE": " PL", " CIRCLE": " CIR",
        " HIGHWAY": " HWY", " PARKWAY": " PKWY", " TERRACE": " TER",
    }
    for old, new in replacements.items():
        s = s.replace(old, new)
    # Normalize interstate/highway trailing directional: "I 10 S" -> "I 10", "HWY 51 N" -> "HWY 51"
    s = _re_norm.sub(r'\b(I|HWY|SR|ROUTE)\s+(\d+)\s+[NSEW]\b', r'\1 \2', s)
    # Normalize state names to abbreviations (TEXAS -> TX, LOUISIANA -> LA, etc.)
    _state_names = {
        "ALABAMA": "AL", "ALASKA": "AK", "ARIZONA": "AZ", "ARKANSAS": "AR",
        "CALIFORNIA": "CA", "COLORADO": "CO", "CONNECTICUT": "CT", "DELAWARE": "DE",
        "FLORIDA": "FL", "GEORGIA": "GA", "HAWAII": "HI", "IDAHO": "ID",
        "ILLINOIS": "IL", "INDIANA": "IN", "IOWA": "IA", "KANSAS": "KS",
        "KENTUCKY": "KY", "LOUISIANA": "LA", "MAINE": "ME", "MARYLAND": "MD",
        "MASSACHUSETTS": "MA", "MICHIGAN": "MI", "MINNESOTA": "MN", "MISSISSIPPI": "MS",
        "MISSOURI": "MO", "MONTANA": "MT", "NEBRASKA": "NE", "NEVADA": "NV",
        "NEW HAMPSHIRE": "NH", "NEW JERSEY": "NJ", "NEW MEXICO": "NM", "NEW YORK": "NY",
        "NORTH CAROLINA": "NC", "NORTH DAKOTA": "ND", "OHIO": "OH", "OKLAHOMA": "OK",
        "OREGON": "OR", "PENNSYLVANIA": "PA", "RHODE ISLAND": "RI",
        "SOUTH CAROLINA": "SC", "SOUTH DAKOTA": "SD", "TENNESSEE": "TN", "TEXAS": "TX",
        "UTAH": "UT", "VERMONT": "VT", "VIRGINIA": "VA", "WASHINGTON": "WA",
        "WEST VIRGINIA": "WV", "WISCONSIN": "WI", "WYOMING": "WY",
        "DISTRICT OF COLUMBIA": "DC",
    }
    for state_name, state_abbr in _state_names.items():
        s = _re_norm.sub(r"\b" + state_name + r"\b", state_abbr, s)
    # Strip trailing country names
    s = _re_norm.sub(r"\s+(UNITED STATES|USA|US)\s*$", "", s)
    # Strip trailing zip codes (5-digit or 5+4). The +4 separator may be a
    # space here because dashes were replaced with spaces above ("34474-9999"
    # arrives as "34474 9999") — without this, ZIP+4 addresses never dedup.
    s = _re_norm.sub(r'\s+\d{5}([-\s]\d{4})?\s*$', '', s)
    s = " ".join(s.split())
    return s


def _gl_location_id(loc_id):
    """One spelling for a GL schedule's location label: 'location#4', 'Location #4' and
    'Loc 4' are the same location; 'Primary' is location 1."""
    t = re.sub(r"[^a-z0-9]", "", str(loc_id or "").lower())
    m = re.fullmatch(r"(?:location|loc|premises|prem)(?:no|num|number)?0*(\d+)", t)
    if m:
        return "loc" + m.group(1)
    return "loc1" if t in ("primary", "main") else t


def _gl_premises_schedule(gl_cov):
    """Rows of the GL quote's own Schedule of Locations, when gl_premises_audit read it from the
    quote ([{number, address, city, state, zip}]); [] otherwise. When present it is the list of
    hotels the liability quote covers and no count rule may add to it (Downtown Ocala LLC, Dec
    21 2026: the Southlake quote scheduled one of the account's two hotels and the Holiday Inn
    Express, on the property schedule only, still got a Liability tick)."""
    rows = gl_cov.get("premises_schedule") if isinstance(gl_cov, dict) else None
    if not isinstance(rows, list):
        return []
    return [r for r in rows if isinstance(r, dict) and str(r.get("address") or "").strip()]


def _same_premises(addr1, addr2):
    """Two normalized street addresses name the same premises. Stricter than _fuzzy_addr_match:
    when both carry a house number the numbers must be equal, so 1547 and 1551 Bear Creek Pike
    stay two hotels."""
    if not addr1 or not addr2:
        return False
    m1, m2 = re.match(r"^(\d+)\b", addr1), re.match(r"^(\d+)\b", addr2)
    if m1 and m2 and m1.group(1) != m2.group(1):
        return False
    return _fuzzy_addr_match(addr1, addr2)


def _normalize_city(s):
    """Normalize city name for dedup: uppercase, remove spaces/punctuation.
    Handles 'La Place' vs 'LaPlace' vs 'LA PLACE' all mapping to 'LAPLACE'."""
    s = str(s or "").strip().upper()
    s = s.replace(".", "").replace(",", "").replace("-", "").replace("'", "")
    # Remove ALL spaces so 'LA PLACE' == 'LAPLACE' == 'LA  PLACE'
    s = s.replace(" ", "")
    return s


def _levenshtein(s1, s2):
    """Compute Levenshtein edit distance between two strings."""
    if len(s1) < len(s2):
        return _levenshtein(s2, s1)
    if len(s2) == 0:
        return len(s1)
    prev_row = range(len(s2) + 1)
    for i, c1 in enumerate(s1):
        curr_row = [i + 1]
        for j, c2 in enumerate(s2):
            insertions = prev_row[j + 1] + 1
            deletions = curr_row[j] + 1
            substitutions = prev_row[j] + (c1 != c2)
            curr_row.append(min(insertions, deletions, substitutions))
        prev_row = curr_row
    return prev_row[-1]


def _words_fuzzy_equal(w1, w2):
    """Check if two words are equal or differ by at most 2 edits (for words >= 5 chars)."""
    if w1 == w2:
        return True
    # For short words (< 5 chars), require exact match
    if len(w1) < 5 or len(w2) < 5:
        return False
    # Allow edit distance up to 2 for longer words (catches typos like PARRAMORE vs PARRAMOREE)
    max_dist = 2 if min(len(w1), len(w2)) >= 7 else 1
    return _levenshtein(w1, w2) <= max_dist


def _fuzzy_addr_match(addr1, addr2):
    """Check if two normalized addresses refer to the same location.
    Handles cases like '4288 HWY 51' vs '4285 HWY 51' by comparing
    the street name portion after stripping house numbers.
    Also handles typos like 'PARRAMORE RD' vs 'PARRAMOREE RD' via edit distance."""
    import re
    if not addr1 or not addr2:
        return False
    if addr1 == addr2:
        return True
    if addr1 in addr2 or addr2 in addr1:
        return True
    # Extract street name without house number for fuzzy match
    num1 = re.match(r'^(\d+)\s+(.+)', addr1)
    num2 = re.match(r'^(\d+)\s+(.+)', addr2)
    if num1 and num2:
        street1 = num1.group(2)
        street2 = num2.group(2)
        house1 = int(num1.group(1))
        house2 = int(num2.group(1))
        # Same house number (or within 20) and street names match
        if abs(house1 - house2) <= 5:
            if street1 == street2:
                return True
            # Word-level match with edit distance tolerance
            words1 = street1.split()
            words2 = street2.split()
            words1_set = set(words1)
            words2_set = set(words2)
            # Remove common suffixes for comparison
            _suffixes = {'ST', 'AVE', 'BLVD', 'DR', 'RD', 'LN', 'CT', 'PL', 'CIR', 'HWY', 'PKWY', 'TER', 'WAY'}
            core1 = words1_set - _suffixes
            core2 = words2_set - _suffixes
            # Exact subset check
            if core1 and core2 and (core1.issubset(core2) or core2.issubset(core1)):
                return True
            # Fuzzy word matching: check if each core word in the smaller set
            # has a fuzzy match in the larger set (catches typos)
            if core1 and core2:
                smaller, larger = (core1, core2) if len(core1) <= len(core2) else (core2, core1)
                all_match = True
                for sw in smaller:
                    found = False
                    for lw in larger:
                        if _words_fuzzy_equal(sw, lw):
                            found = True
                            break
                    if not found:
                        all_match = False
                        break
                if all_match:
                    return True
            # Also check if one is a substring of the other at word level
            if street1 in street2 or street2 in street1:
                return True
            # Edit distance on full street name (for very similar streets)
            if len(street1) >= 5 and len(street2) >= 5:
                max_dist = 2 if min(len(street1), len(street2)) >= 10 else 1
                if _levenshtein(street1, street2) <= max_dist:
                    return True
    return False


_PROPERTY_ALT_KEYS = tuple(f"property_alt_{_n}" for _n in range(1, _PROPERTY_ALT_MAX + 1))


def _property_policy_addresses(cov):
    """(normalized street, normalized city, state) for each hotel a property policy schedules,
    from its schedule_of_values / coverage_by_location rows or its own address field."""
    if not isinstance(cov, dict):
        return []
    raw = []
    for key in ("schedule_of_values", "coverage_by_location"):
        rows = cov.get(key)
        for row in rows if isinstance(rows, list) else []:
            if isinstance(row, dict):
                a = row.get("address") or row.get("location") or ""
                if isinstance(a, str):
                    raw.append(a)
    for key in ("address", "property_address", "location_address", "insured_location"):
        if isinstance(cov.get(key), str):
            raw.append(cov[key])
    out, seen = [], set()
    for a in raw:
        a = re.sub(r"^\s*[\w-]+\s*:\s*(?=\d)", "", a.strip())   # "2-1: 4041 Harney Street, ..."
        if not re.search(r"\d+\s+\w+", a):
            continue
        parts = [p.strip() for p in a.split(",") if p.strip()]
        street, rest = (parts[0] if parts else a), parts[1:]
        city = state = ""
        if rest:
            m = re.fullmatch(r"(?:(.*?)\s+)?([A-Z]{2})(?:\s+\d{5}(?:-\d{4})?)?", rest[-1])
            if m:
                state = m.group(2)
                rest = rest[:-1] + ([m.group(1)] if m.group(1) else [])
            if rest:
                city = rest[-1]
        k = (_normalize_addr(street), _normalize_city(city), state)
        if k[0] and k not in seen:
            seen.add(k)
            out.append(k)
    return out


def _separate_property_policies(coverages):
    """Property policies placed beside the main one for OTHER hotels: [(key, cov, addresses)]
    for each property_alt slot whose scheduled hotels are not on the main property policy
    (WS Management, Nov 16 2026: a Canopius policy for one hotel next to the HotelBound
    master). A competing quote for the same hotels, or a policy without addresses, is not
    listed, so its values are never added to the account's."""
    coverages = coverages if isinstance(coverages, dict) else {}
    main = [a[0] for a in _property_policy_addresses(coverages.get("property"))]
    if not main:
        return []
    out = []
    for k in _PROPERTY_ALT_KEYS:
        cov = coverages.get(k)
        if not (isinstance(cov, dict) and str(cov.get("carrier") or "").strip()):
            continue
        addrs = _property_policy_addresses(cov)
        if addrs and not any(_fuzzy_addr_match(a[0], m) for a in addrs for m in main):
            out.append((k, cov, addrs))
    return out


def _dedup_locations(raw_locations):
    """Deduplicate locations by normalized address + building name.
    Preserves distinct buildings at the same campus address (e.g., multi-building hotel)."""
    seen_keys = set()
    locations = []
    for loc in raw_locations or []:
        if not isinstance(loc, dict):
            if isinstance(loc, str) and loc.strip():
                loc = {"address": loc.strip()}   # a bare address line from the model
            else:
                continue
        addr_key = (_normalize_addr(loc.get("address", "")) + "|" + 
                    _normalize_city(loc.get("city", "")) + "|" +
                    _normalize_state(loc.get("state", "")))
        # Include building/location name to preserve distinct buildings at same address
        bldg_name = (loc.get("name", "") or "").strip().upper()
        composite_key = addr_key + "|" + bldg_name if bldg_name else addr_key
        if composite_key not in seen_keys:
            seen_keys.add(composite_key)
            locations.append(loc)
    return locations


def generate_locations(doc, data):
    """Section 8: Locations — unified schedule with Property/Liability coverage checkmarks."""
    import re
    add_page_break(doc)
    add_section_header(doc, "Schedule of Locations")
    
    raw_locations = data.get("locations", [])
    locations = _dedup_locations(raw_locations)
    sov_data = data.get("sov_data")
    coverages = data.get("coverages", {})

    # Patch AA: does a property-type coverage with an actual carrier exist?
    # An SOV upload alone does NOT mean property was quoted — liability-only
    # accounts upload the SOV for locations/named insureds/exposures only.
    _has_property_cov = any(
        isinstance(coverages.get(_pk), dict) and str(coverages.get(_pk, {}).get("carrier") or "").strip()
        for _pk in ("property", "excess_property", "excess_property_2")
    )
    
    # Build a master list of all locations from all sources
    # Each entry: {name, address, city, state, tiv, on_property, on_liability}
    master_locations = []
    seen_addr_keys = set()
    
    # --- Determine which addresses are on the PROPERTY policy ---
    property_addr_keys = set()
    if sov_data and sov_data.get("locations"):
        for loc in sov_data["locations"]:
            addr_key = (_normalize_addr(loc.get("address", "")) + "|" +
                       _normalize_city(loc.get("city", "")) + "|" +
                       _normalize_state(loc.get("state", "")))
            property_addr_keys.add(addr_key)
    elif "property" in coverages:
        # If no SOV, try to use property quote's schedule_of_values for property addresses
        prop_cov = coverages.get("property", {})
        prop_sov = prop_cov.get("schedule_of_values", []) if isinstance(prop_cov, dict) else []
        if prop_sov:
            for s in prop_sov:
                if isinstance(s, dict):
                    addr = s.get("address", "") or s.get("location", "")
                    if addr:
                        parts = [p.strip() for p in addr.split(",")]
                        street = parts[0] if parts else addr
                        city = parts[1] if len(parts) >= 2 else ""
                        state = ""
                        if len(parts) >= 3:
                            st_m = re.match(r'([A-Z]{2})', parts[2].strip().upper())
                            if st_m: state = st_m.group(1)
                        addr_key = (_normalize_addr(street) + "|" +
                                   _normalize_city(city) + "|" +
                                   state.strip().upper())
                        property_addr_keys.add(addr_key)
        # If still no property addresses from schedule_of_values, try matching
        # property coverage's location/address fields from the extraction
        if not property_addr_keys:
            prop_addr = prop_cov.get("address", "") or prop_cov.get("location", "") or prop_cov.get("insured_location", "")
            if prop_addr and isinstance(prop_addr, str) and len(prop_addr.strip()) > 4:
                parts = [p.strip() for p in prop_addr.split(",")]
                street = parts[0] if parts else prop_addr
                city = parts[1] if len(parts) >= 2 else ""
                state = ""
                if len(parts) >= 3:
                    st_m = re.match(r'([A-Z]{2})', parts[2].strip().upper())
                    if st_m: state = st_m.group(1)
                addr_key = (_normalize_addr(street) + "|" +
                           _normalize_city(city) + "|" +
                           state.strip().upper())
                property_addr_keys.add(addr_key)
        # A separate property policy for other hotels (property_alt_*, e.g. one hotel placed
        # outside the HotelBound master) puts those hotels on property as well.
        if property_addr_keys:
            for _ak, _acov, _aaddrs in _separate_property_policies(coverages):
                for _st, _ct, _sa in _aaddrs:
                    property_addr_keys.add(_st + "|" + _ct + "|" + _sa)

    # Property-side keys (Oct 12 2026): the HUB Hospitality SOV lists liability-only hotels
    # with $0 TIV next to the property hotels (Jasmin: Courtyard Orlando on the Starr property
    # quote, the two Fairfield Inns liability/umbrella only). When the SOV mixes TIV and $0
    # rows, only the rows with TIV get the property checkmark. property_addr_keys stays the
    # full location universe for the liability rules below.
    property_cov_keys = set(property_addr_keys)
    if sov_data and sov_data.get("locations"):
        _tiv_keys, _zero_keys = set(), set()
        for _sl in sov_data["locations"]:
            if not isinstance(_sl, dict):
                continue
            _sk = (_normalize_addr(_sl.get("address", "")) + "|" +
                   _normalize_city(_sl.get("city", "")) + "|" +
                   _normalize_state(_sl.get("state", "")))
            try:
                _st = float(_parse_currency(_sl.get("tiv") or 0) or 0)
            except (TypeError, ValueError):
                _st = 0
            (_tiv_keys if _st > 0 else _zero_keys).add(_sk)
        if _tiv_keys and _zero_keys:
            property_cov_keys = _tiv_keys
            logger.info(f"Schedule of Locations - SOV mixes TIV and $0 rows: {len(_tiv_keys)} "
                        f"property location(s), {len(_zero_keys - _tiv_keys)} liability-only")

    # FALLBACK: If property coverage exists but we still have NO property addresses
    # (no SOV uploaded, no schedule_of_values, no parseable address fields),
    # then all locations should get the property checkmark. A property quote
    # was uploaded — those locations are on it.
    _property_covers_all = (_has_property_cov and not property_addr_keys)
    if _property_covers_all:
        logger.info("Schedule of Locations - property quote exists but no addresses extracted; defaulting all locations to property-covered")

    # --- Determine which addresses are on the LIABILITY policy ---
    liability_addr_keys = set()
    gl_cov = coverages.get("general_liability", {})
    gl_classes = gl_cov.get("schedule_of_classes", []) if isinstance(gl_cov, dict) else []
    for entry in gl_classes:
        if isinstance(entry, dict):
            addr = entry.get("address", "")
            if addr:
                norm_gl_addr = _normalize_addr(addr)
                # Try to find matching city/state from SOV or locations using fuzzy matching
                matched = False
                for loc in (sov_data.get("locations", []) if sov_data else []) + locations:
                    loc_addr_norm = _normalize_addr(loc.get("address", ""))
                    if _fuzzy_addr_match(norm_gl_addr, loc_addr_norm):
                        addr_key = (loc_addr_norm + "|" +
                                   _normalize_city(loc.get("city", "")) + "|" +
                                   _normalize_state(loc.get("state", "")))
                        liability_addr_keys.add(addr_key)
                        matched = True
                        break
                if not matched:
                    # Also try parsing city/state from the GL address itself
                    parts = [p.strip() for p in addr.split(",")]
                    street = parts[0] if parts else addr
                    city = ""
                    state = ""
                    if len(parts) >= 3:
                        city = parts[1]
                        st_m = re.match(r'([A-Z]{2})\s*\d*', parts[2].strip().upper())
                        if st_m: state = st_m.group(1)
                    elif len(parts) == 2:
                        st_m = re.match(r'([A-Z]{2})\s*\d*', parts[1].strip().upper())
                        if st_m:
                            state = st_m.group(1)
                        else:
                            city = parts[1]
                    liability_addr_keys.add(_normalize_addr(street) + "|" + _normalize_city(city) + "|" + state.strip().upper())
    logger.info(f"Schedule of Locations - liability_addr_keys: {liability_addr_keys}")

    # Count unique PHYSICAL locations on the GL schedule_of_classes
    # (GL entries use identifiers like "Primary", "location#3" rather than addresses)
    _skip_gl_loc_classes = {"hired auto", "non-owned auto", "loss control", "package store",
                            "category vi", "sundry", "flat"}
    gl_unique_loc_ids = set()
    for entry in gl_classes:
        if isinstance(entry, dict):
            loc_id = (entry.get("location", "") or "").strip().lower()
            classification = (entry.get("classification", "") or "").lower()
            if any(skip in classification for skip in _skip_gl_loc_classes):
                continue
            # Only count entries that represent physical locations
            if loc_id and loc_id not in ("", "n/a", "all", "various"):
                gl_unique_loc_ids.add(_gl_location_id(loc_id))

    # If GL schedule has >= as many unique locations as property, GL covers ALL property locations
    # In this case, mark all property addresses as liability-covered
    if gl_unique_loc_ids and len(gl_unique_loc_ids) >= len(property_addr_keys):
        logger.info(f"Schedule of Locations - GL has {len(gl_unique_loc_ids)} unique locations "
                     f">= {len(property_addr_keys)} property locations. Marking ALL property locations as liability-covered.")
        liability_addr_keys.update(property_addr_keys)
    elif gl_unique_loc_ids and len(gl_unique_loc_ids) > len(liability_addr_keys):
        # GL has more locations than we matched — likely all property locations are GL-covered
        # but we couldn't match addresses because GL uses "location#N" references
        logger.info(f"Schedule of Locations - GL has {len(gl_unique_loc_ids)} unique locations "
                     f"but only {len(liability_addr_keys)} address matches. Adding all property addresses.")
        liability_addr_keys.update(property_addr_keys)

    # BLANKET GL RULE: In hospitality, if a GL policy exists with a carrier
    # and schedule_of_classes entries, the GL covers ALL property locations.
    # Schedule_of_classes is for rating/classification, not coverage limitation.
    _gl_carrier = gl_cov.get("carrier", "") if isinstance(gl_cov, dict) else ""
    if _gl_carrier and len(gl_classes) >= 3 and property_addr_keys:
        if not liability_addr_keys.issuperset(property_addr_keys):
            logger.info(f"GL blanket rule: carrier with {len(gl_classes)} schedule entries "
                         f"-- marking all {len(property_addr_keys)} property locations as GL-covered")
            liability_addr_keys.update(property_addr_keys)

    
    # --- Pre-scan designated premises to add to liability_addr_keys ---
    
    # PRIMARY SOURCE: designated_premises array (extracted by GPT from CG2144/NXLL110)
    _cg2144_addrs = []  # Save parsed addresses for the fourth pass later
    designated_premises = gl_cov.get("designated_premises", []) if isinstance(gl_cov, dict) else []
    for raw_addr in designated_premises:
        if not isinstance(raw_addr, str) or not raw_addr.strip() or len(raw_addr.strip()) < 5:
            continue
        raw_addr = raw_addr.strip()
        _cg2144_addrs.append(raw_addr)
        parts = [p.strip() for p in raw_addr.split(",")]
        street = parts[0] if parts else raw_addr
        city = ""
        state = ""
        if len(parts) >= 3:
            city = parts[1]
            st_m = re.match(r'([A-Z]{2})\s*\d*', parts[2].strip().upper())
            if st_m: state = st_m.group(1)
        elif len(parts) == 2:
            st_m = re.match(r'([A-Z]{2})\s*\d*', parts[1].strip().upper())
            if st_m:
                state = st_m.group(1)
            else:
                city = parts[1]
        addr_key = (_normalize_addr(street) + "|" + _normalize_city(city) + "|" + state.strip().upper())
        liability_addr_keys.add(addr_key)
        # Also try matching against SOV/locations for better key resolution using fuzzy matching
        norm_street = _normalize_addr(street)
        for loc in (sov_data.get("locations", []) if sov_data else []) + locations:
            loc_addr_norm = _normalize_addr(loc.get("address", ""))
            if _fuzzy_addr_match(norm_street, loc_addr_norm):
                resolved_key = (loc_addr_norm + "|" +
                               _normalize_city(loc.get("city", "")) + "|" +
                               _normalize_state(loc.get("state", "")))
                liability_addr_keys.add(resolved_key)
                break
    
    # FALLBACK: Parse CG2144/NXLL110 form descriptions for addresses
    gl_forms = gl_cov.get("forms_endorsements", []) if isinstance(gl_cov, dict) else []
    for form in gl_forms:
        if not isinstance(form, dict):
            continue
        desc = (form.get("description", "") or "").upper()
        if not any(kw in desc for kw in ["DESIGNATED PREMISES", "CG 21 44", "CG2144", "NXLL110", "NXLL 110", "LIMITATION OF COVERAGE"]):
            continue
        # Parse numbered addresses: "1) 4285 Highway 51, LaPlace, LA 70068"
        addr_pattern = re.findall(r'\d+\)\s*(.+?)(?=\s*\d+\)|$)', desc, re.DOTALL)
        if not addr_pattern:
            addr_pattern = [a.strip() for a in re.split(r'[;\n]', desc) if re.search(r'\d+\s+\w+', a.strip())]
        for raw_addr in addr_pattern:
            raw_addr = raw_addr.strip().rstrip(',')
            if not raw_addr or len(raw_addr) < 5:
                continue
            _cg2144_addrs.append(raw_addr)
            # Parse city/state from address
            parts = [p.strip() for p in raw_addr.split(",")]
            street = parts[0] if parts else raw_addr
            city = ""
            state = ""
            if len(parts) >= 3:
                city = parts[1]
                st_m = re.match(r'([A-Z]{2})\s*\d*', parts[2].strip().upper())
                if st_m: state = st_m.group(1)
            elif len(parts) == 2:
                st_m = re.match(r'([A-Z]{2})\s*\d*', parts[1].strip().upper())
                if st_m:
                    state = st_m.group(1)
                else:
                    city = parts[1]
            addr_key = (_normalize_addr(street) + "|" + _normalize_city(city) + "|" + state.strip().upper())
            liability_addr_keys.add(addr_key)
            # Also try matching against SOV/locations for better key resolution using fuzzy matching
            norm_street_cg = _normalize_addr(street)
            for loc in (sov_data.get("locations", []) if sov_data else []) + locations:
                loc_addr_norm_cg = _normalize_addr(loc.get("address", ""))
                if _fuzzy_addr_match(norm_street_cg, loc_addr_norm_cg):
                    resolved_key = (loc_addr_norm_cg + "|" +
                                   _normalize_city(loc.get("city", "")) + "|" +
                                   _normalize_state(loc.get("state", "")))
                    liability_addr_keys.add(resolved_key)
                    break
    
    # DESIGNATED PREMISES FALLBACK: If GL designated_premises count >= property locations,
    # all property locations are liability-covered (GL covers at least as many as property)
    if designated_premises and len(designated_premises) >= len(property_addr_keys) and property_addr_keys:
        logger.info(f"Schedule of Locations - designated_premises has {len(designated_premises)} entries "
                     f">= {len(property_addr_keys)} property locations. Marking ALL property as liability-covered.")
        liability_addr_keys.update(property_addr_keys)

    # NOTE: Blanket liability fallback removed. Multi-pass extraction (Pass 3) in
    # proposal_extractor.py now handles focused address extraction for GL when
    # designated_premises is empty. Liability checkmarks are only applied to
    # locations explicitly confirmed on the liability quote per Stefan's rule.

    # FALLBACK: If GL quote has sparse data ("See attached for Schedule of Locations"),
    # assume ALL property locations are GL-covered. This handles renewals where the
    # GL quote says "See attached for Schedule of Locations" but the attachment isn't in the PDF.
    _gl_has_sparse_data = (len(gl_classes) + len(designated_premises)) < 3
    if _gl_carrier and _gl_has_sparse_data and property_addr_keys and sov_data and sov_data.get("locations"):
        logger.info(f"GL has sparse location data ({len(gl_classes)} classes, {len(designated_premises)} designated_premises) "
                   f"— assuming all {len(property_addr_keys)} property locations are GL-covered")
        liability_addr_keys.update(property_addr_keys)

    # HEURISTIC: If GL designated_premises covers majority (>=50%) of property locations,
    # the GL likely covers ALL property locations but extraction missed some addresses.
    if not _gl_has_sparse_data and designated_premises and property_addr_keys:
        _dp_matched = 0
        for dp_addr in designated_premises:
            if isinstance(dp_addr, str) and dp_addr.strip():
                dp_norm = _normalize_addr(dp_addr)
                for pk in property_addr_keys:
                    pk_addr = pk.split("|")[0] if "|" in pk else pk
                    if _fuzzy_addr_match(dp_norm, pk_addr):
                        _dp_matched += 1
                        break
        if _dp_matched >= len(property_addr_keys) * 0.5 and _dp_matched < len(property_addr_keys):
            logger.info(f"GL designated_premises matched {_dp_matched} of {len(property_addr_keys)} property locations "
                       f"(>=50%) -- marking all property locations as GL-covered")
            liability_addr_keys.update(property_addr_keys)
    
    # --- THE GL QUOTE'S OWN SCHEDULE OF LOCATIONS DECIDES (Downtown Ocala LLC, Dec 21 2026) ---
    # When gl_premises_audit read the quote's location schedule, a hotel gets a Liability tick
    # only if it is on that list. The count rules above (blanket GL, sparse data, >=50%) are for
    # quotes whose list is not in the PDF; here it is, so their result is replaced.
    _gl_sched_rows = _gl_premises_schedule(gl_cov)
    _gl_sched_streets = [(_normalize_addr(_r.get("address", "")), _normalize_state(_r.get("state", "")))
                         for _r in _gl_sched_rows]

    def _on_gl_schedule(addr_norm, state_norm=""):
        return any(_same_premises(addr_norm, _s) and (not state_norm or not _st or state_norm == _st)
                   for _s, _st in _gl_sched_streets)

    if _gl_sched_rows:
        _sched_keys = set()
        for _r in _gl_sched_rows:
            _sched_keys.add(_normalize_addr(_r.get("address", "")) + "|" + _normalize_city(_r.get("city", ""))
                            + "|" + _normalize_state(_r.get("state", "")))
        for loc in (sov_data.get("locations", []) if sov_data else []) + locations:
            if not isinstance(loc, dict):
                continue
            _ln, _ls = _normalize_addr(loc.get("address", "")), _normalize_state(loc.get("state", ""))
            if _on_gl_schedule(_ln, _ls):
                _sched_keys.add(_ln + "|" + _normalize_city(loc.get("city", "")) + "|" + _ls)
        _dropped = sorted(k for k in property_addr_keys if k in liability_addr_keys and k not in _sched_keys)
        logger.info(f"Schedule of Locations - the GL quote's own schedule lists {len(_gl_sched_rows)} location(s); "
                    f"Liability ticks follow it. Not on it: {_dropped}")
        liability_addr_keys = _sched_keys

    # --- Build master location list ---
    # _fuzzy_addr_match is now a module-level function (used by both generate_locations and generate_information_summary)
    
    # --- SOV CROSS-CHECK: detect locations missing from the GL rating schedule ---
    # Some carriers (e.g. Berkley) rate GL per location on gross sales but omit one or
    # more SOV locations from the rating schedule. The blanket rules above would have
    # marked every property location as liability-covered. When the GL is gross-sales
    # rated and the schedule has FEWER rated hotel locations than the SOV, reconcile by
    # matching each SOV location gross sales to a rated exposure; any SOV location with
    # no matching exposure is flagged and NOT given a liability checkmark.
    def _money_to_int(v):
        try:
            import re as _re
            digits = _re.sub(r"[^0-9.]", "", str(v or ""))
            if not digits:
                return 0
            return int(round(float(digits)))
        except Exception:
            return 0
    _gl_missing_loc_keys = set()
    _missing_liability_details = []
    try:
        _sov_locs = sov_data.get("locations", []) if sov_data else []
        _gl_exposures = []
        for _e in gl_classes:
            if not isinstance(_e, dict):
                continue
            _cls = (_e.get("classification", "") or "").lower()
            _code = str(_e.get("class_code", "") or "")
            if not ("hotel" in _cls or "motel" in _cls or _code.startswith("4519")):
                continue
            _amt = _money_to_int(_e.get("exposure"))
            if _amt > 0:
                _gl_exposures.append(_amt)
        # Only activate when the GL is gross-sales rated AND fewer rated hotel rows than SOV locations
        if _sov_locs and _gl_exposures and len(_gl_exposures) < len(_sov_locs):
            # Patch AA: COMBINED-BASIS GUARD. Carriers (e.g. Berkley) often rate
            # ALL locations on a single exposure line whose amount is the SUM of
            # the SOV locations' sales (Lakeland: $6,635,000 = $3.8M + $2.835M).
            # If the rated total matches the combined SOV sales, nothing is
            # missing — skip the per-location matching entirely.
            _sum_exp = sum(_gl_exposures)
            _sum_sales = sum(_money_to_int(_l.get("total_sales") or _l.get("hotel_sales"))
                             for _l in _sov_locs)
            _sum_tol = max(2, int(_sum_sales * 0.01))
            if _sum_sales > 0 and abs(_sum_exp - _sum_sales) <= _sum_tol:
                logger.info(
                    f"SOV cross-check: rated exposure total {_sum_exp} matches combined "
                    f"SOV sales {_sum_sales} — combined-basis rating covers all locations")
            else:
                _remaining = list(_gl_exposures)
                for _loc in _sov_locs:
                    _gs = _money_to_int(_loc.get("total_sales") or _loc.get("hotel_sales"))
                    _matched = False
                    if _gs > 0:
                        _tol = max(2, int(_gs * 0.005))
                        for _idx, _amt in enumerate(_remaining):
                            if abs(_amt - _gs) <= _tol:
                                _remaining.pop(_idx)
                                _matched = True
                                break
                    if not _matched:
                        _akey = (_normalize_addr(_loc.get("address", "")) + "|" +
                                 _normalize_city(_loc.get("city", "")) + "|" +
                                 _normalize_state(_loc.get("state", "")))
                        _gl_missing_loc_keys.add(_akey)
                        _nm = (_loc.get("dba") or _loc.get("hotel_flag") or
                               _loc.get("corporate_name") or "").strip()
                        _missing_liability_details.append({
                            "name": _nm, "address": _loc.get("address", ""),
                            "city": _loc.get("city", ""), "state": _loc.get("state", ""),
                        })
                # Patch AA: if NO SOV location matched ANY rated exposure, the GL
                # is simply rated on a different basis (combined, TIV, per-unit) —
                # flagging every single location as uncovered is certainly wrong.
                if _gl_missing_loc_keys and len(_gl_missing_loc_keys) >= len(_sov_locs):
                    logger.info(
                        "SOV cross-check: zero SOV locations matched any rated exposure — "
                        "rating basis differs; skipping missing-location flags")
                    _gl_missing_loc_keys.clear()
                    _missing_liability_details.clear()
                elif _gl_missing_loc_keys:
                    logger.warning(
                        f"SOV cross-check: {len(_gl_missing_loc_keys)} SOV location(s) not on GL rating "
                        f"schedule ({len(_gl_exposures)} rated vs {len(_sov_locs)} SOV): "
                        f"{[d['name'] or d['address'] for d in _missing_liability_details]}")
    except Exception as _xc:
        logger.warning(f"SOV cross-check skipped: {_xc}")

    # --- GL PREMISES LIST vs THE PROPERTY QUOTE'S SCHEDULE (no SOV; WG Hotel, Nov 24 2026) ---
    # HotelBound scheduled 3901 Old Street Road, Bensalem; the GL quote listed five of the six
    # scheduled hotels plus 4055 Street Rd, Bensalem. The count rules above ("GL lists at least as
    # many locations as property") then gave every scheduled hotel a liability checkmark. When
    # the GL's own list matches most of the schedule, names a hotel the schedule does not have
    # AND leaves a scheduled hotel out, that hotel is not on the GL quote: no checkmark.
    _gl_not_listed_streets = []
    if not (sov_data and sov_data.get("locations")) and property_cov_keys:
        _gl_streets = []
        for _ga in list(designated_premises) + [(_e.get("address") if isinstance(_e, dict) else "") for _e in gl_classes]:
            if isinstance(_ga, str) and re.search(r"\d+\s+\w+", _ga):
                _gn = _normalize_addr(_ga.split(",")[0])
                if _gn and not any(_fuzzy_addr_match(_gn, _x) for _x in _gl_streets):
                    _gl_streets.append(_gn)
        _prop_streets = {_pk: _pk.split("|")[0] for _pk in property_cov_keys if _pk.split("|")[0]}
        _gl_hits = [_g for _g in _gl_streets if any(_fuzzy_addr_match(_g, _s) for _s in _prop_streets.values())]
        _gl_only = [_g for _g in _gl_streets if _g not in _gl_hits]
        _prop_only = [_pk for _pk, _s in _prop_streets.items()
                      if not any(_fuzzy_addr_match(_g, _s) for _g in _gl_streets)]
        if _gl_only and _prop_only and len(_gl_hits) * 2 >= len(_gl_streets):
            _gl_missing_loc_keys.update(_prop_only)
            _gl_not_listed_streets = [(_prop_streets[_pk], _pk.split("|")[2] if _pk.count("|") == 2 else "")
                                      for _pk in _prop_only]
            logger.info(f"Schedule of Locations - GL lists {len(_gl_streets)} premises, {len(_gl_hits)} on the "
                        f"property schedule; not on the GL list (no liability checkmark): {_prop_only}; "
                        f"GL only: {_gl_only}")

    def _gl_not_listed(addr_key):
        _p = addr_key.split("|")
        return any(_fuzzy_addr_match(_p[0], _s) and (not _st or len(_p) < 3 or not _p[2] or _p[2] == _st)
                   for _s, _st in _gl_not_listed_streets)

    # Helper: check if an addr_key matches any key in liability_addr_keys using fuzzy matching
    def _is_on_liability(addr_key):
        """Check if addr_key is in liability_addr_keys, with fuzzy address matching."""
        if addr_key in _gl_missing_loc_keys or _gl_not_listed(addr_key):
            return False
        if _gl_sched_rows:
            _kp = addr_key.split("|")
            return _on_gl_schedule(_kp[0], _kp[2] if len(_kp) == 3 else "")
        if addr_key in liability_addr_keys:
            return True
        # Fuzzy match: compare the street portion of the addr_key against all liability keys
        parts = addr_key.split("|")
        if len(parts) != 3:
            return False
        addr_norm = parts[0]
        state_norm = parts[2]
        for lk in liability_addr_keys:
            lk_parts = lk.split("|")
            if len(lk_parts) != 3:
                continue
            # Must match state (or one is empty)
            if state_norm and lk_parts[2] and state_norm != lk_parts[2]:
                continue
            if _fuzzy_addr_match(addr_norm, lk_parts[0]):
                return True
        return False
    
    # Helper: check if an addr_key matches any key in property_addr_keys
    # Uses STRICT matching (exact normalized address) — no fuzzy tolerance
    # Property checkmarks must be precise: only SOV/property quote locations
    def _is_on_property(addr_key):
        """Check if addr_key is in property_addr_keys. Strict match only.
        NOTE: _property_covers_all fallback is handled at prop_cell level, not here.
        This prevents GL-only locations from being falsely marked as property-covered."""
        # Patch AA: no property-type coverage quoted -> nothing is property-covered,
        # even though property_addr_keys is populated from the SOV (those keys are
        # still needed as the location universe for the liability blanket rules).
        if not _has_property_cov:
            return False
        if addr_key in property_cov_keys:
            return True
        # Also try matching just the street portion (ignoring city differences)
        parts = addr_key.split("|")
        if len(parts) != 3:
            return False
        addr_norm = parts[0]
        state_norm = parts[2]
        for pk in property_cov_keys:
            pk_parts = pk.split("|")
            if len(pk_parts) != 3:
                continue
            if state_norm and pk_parts[2] and state_norm != pk_parts[2]:
                continue
            # STRICT: normalized addresses must be identical (no house number tolerance)
            if addr_norm == pk_parts[0]:
                return True
        return False
    
    # First: SOV locations (property locations)
    # Determine fallback corporate name from SOV summary or client_info
    _fallback_corp = ""
    if sov_data and sov_data.get("summary", {}).get("named_insured"):
        _ni = sov_data["summary"]["named_insured"]
        # If named_insured contains " - ", split into corp and DBA
        if " - " in _ni:
            _fallback_corp = _ni.split(" - ")[0].strip()
        else:
            _fallback_corp = _ni.strip()
    if not _fallback_corp:
        _fallback_corp = (data.get("client_info", {}).get("client_name", "") or "").strip()
    
    # Build a lookup of user-edited location names from data["locations"] array
    # The web UI stores name overrides in locations[i].name
    _name_overrides = {}  # addr_key -> user-edited name
    for ui_loc in data.get("locations", []):
        ui_addr_key = (_normalize_addr(ui_loc.get("address", "")) + "|" +
                      _normalize_city(ui_loc.get("city", "")) + "|" +
                      _normalize_state(ui_loc.get("state", "")))
        ui_name = (ui_loc.get("name", "") or "").strip()
        if ui_name and ui_addr_key != "||":
            _name_overrides[ui_addr_key] = ui_name
    
    # SKIP vacant land — it belongs on property SOV but NOT on the Schedule of Locations
    if sov_data and sov_data.get("locations"):
        for loc in sov_data["locations"]:
            # Filter out vacant land from Schedule of Locations
            desc = (loc.get("description", "") or loc.get("hotel_flag", "") or
                    loc.get("occupancy", "") or loc.get("dba", "") or "").lower()
            if "vacant" in desc or ("land" in desc and "hotel" not in desc and "inn" not in desc):
                # Still track the addr_key so we don't re-add it later
                addr_key = (_normalize_addr(loc.get("address", "")) + "|" +
                           _normalize_city(loc.get("city", "")) + "|" +
                           _normalize_state(loc.get("state", "")))
                seen_addr_keys.add(addr_key)
                continue
            
            addr_key = (_normalize_addr(loc.get("address", "")) + "|" +
                       _normalize_city(loc.get("city", "")) + "|" +
                       _normalize_state(loc.get("state", "")))
            
            # Check for user-edited name override first
            if addr_key in _name_overrides:
                name = _name_overrides[addr_key]
            else:
                # Build "Corporate Name - DBA" format for property name
                corporate_name = (loc.get("corporate_name", "") or "").strip()
                if not corporate_name:
                    corporate_name = _fallback_corp
                dba = (loc.get("dba", "") or loc.get("hotel_flag", "") or "").strip()
                if corporate_name and dba:
                    name = f"{corporate_name} - {dba}"
                elif dba:
                    name = dba
                elif corporate_name:
                    name = corporate_name
                else:
                    name = "Pending"
            tiv = loc.get("tiv", 0)
            on_liab = _is_on_liability(addr_key)
            logger.info(f"Schedule of Locations - SOV loc: addr_key={addr_key}, name={name}, on_liability={on_liab}")
            master_locations.append({
                "name": name,
                "address": loc.get("address", ""),
                "city": loc.get("city", ""),
                "state": loc.get("state", ""),
                "tiv": tiv,
                "on_property": _is_on_property(addr_key),
                "on_liability": on_liab,
            })
            seen_addr_keys.add(addr_key)
    
    # Second: extracted locations not already in SOV (skip vacant land)
    for loc in locations:
        if not isinstance(loc, dict):
            continue
        desc_check = (loc.get("description", "") or loc.get("corporate_entity", "") or "").lower()
        if "vacant" in desc_check or ("land" in desc_check and "hotel" not in desc_check):
            # Track but skip
            addr_key = (_normalize_addr(loc.get("address", "")) + "|" +
                       _normalize_city(loc.get("city", "")) + "|" +
                       _normalize_state(loc.get("state", "")))
            seen_addr_keys.add(addr_key)
            continue
        addr_key = (_normalize_addr(loc.get("address", "")) + "|" +
                   _normalize_city(loc.get("city", "")) + "|" +
                   _normalize_state(loc.get("state", "")))
        if addr_key not in seen_addr_keys and loc.get("address"):
            # Build "Corporate Name - DBA" format. Prefer the extractor-provided name (DBA / hotel
            # brand) over the ATC occupancy description so we never display "Hotel/Motel" as the
            # Property Name in the Schedule of Locations.
            _loc_name = (loc.get("name") or "").strip()
            _loc_corp = (loc.get("corporate_entity") or "").strip()
            _loc_dba = (loc.get("dba") or loc.get("hotel_flag") or "").strip()
            _loc_desc = (loc.get("description") or "").strip()
            _placeholder_names = {"hotel/motel", "hotel", "motel", "hotel or motel", "apartments",
                                  "general commercial", "retail", "office", "condominium", "pending"}
            if _loc_name.lower() in _placeholder_names:
                _loc_name = ""
            if _loc_corp and _loc_dba:
                name = f"{_loc_corp} - {_loc_dba}"
            elif _loc_name:
                name = _loc_name
            elif _loc_dba:
                name = _loc_dba
            elif _loc_corp:
                name = _loc_corp
            elif _loc_desc and _loc_desc.lower() not in _placeholder_names:
                name = _loc_desc
            else:
                _ci = data.get("client_info") or {}
                _ci_corp = (_ci.get("named_insured") or "").strip()
                _ci_dba = (_ci.get("dba") or "").strip()
                if _ci_corp and _ci_dba:
                    name = f"{_ci_corp} - {_ci_dba}"
                elif _ci_dba:
                    name = _ci_dba
                elif _ci_corp:
                    name = _ci_corp
                else:
                    name = "Pending"
            try:
                # the model sometimes returns TIV as "$10,177,974.00"
                _tiv_val = float(_parse_currency(loc.get("tiv") or 0) or 0)
            except (TypeError, ValueError):
                _tiv_val = 0
            master_locations.append({
                "name": name,
                "address": loc.get("address", ""),
                "city": loc.get("city", ""),
                "state": loc.get("state", ""),
                "tiv": _tiv_val,
                "on_property": _is_on_property(addr_key),
                "on_liability": _is_on_liability(addr_key),
            })
            seen_addr_keys.add(addr_key)
    
    # Third: GL schedule_of_classes locations not already in master list
    # This catches liability-only locations (e.g., LaPlace, vacant land) that aren't on SOV or extracted locations
    import re
    gl_seen_addrs = set()  # Deduplicate GL entries (multiple classes per location)
    
    for entry in gl_classes:
        if not isinstance(entry, dict):
            continue
        addr = entry.get("address", "")
        if not addr:
            continue
        # Skip vacant land entries from GL schedule
        classification = (entry.get("classification", "") or "").lower()
        if "vacant" in classification or ("land" in classification and "hotel" not in classification):
            continue
        # Parse address - may contain "Street, City, ST ZIP" or just street
        addr_norm = _normalize_addr(addr)
        if addr_norm in gl_seen_addrs:
            continue
        gl_seen_addrs.add(addr_norm)
        
        # Check if this address is already in the master list using fuzzy matching
        already_in = False
        for ml in master_locations:
            ml_addr_norm = _normalize_addr(ml.get("address", ""))
            if _fuzzy_addr_match(addr_norm, ml_addr_norm):
                # Mark existing location as on_liability if not already
                ml["on_liability"] = True
                already_in = True
                break
        
        if not already_in:
            # Try to parse city/state from the address string (e.g., "4285 Highway 51, LaPlace, LA 70068")
            parts = [p.strip() for p in addr.split(",")]
            street = parts[0] if parts else addr
            city = ""
            state = ""
            if len(parts) >= 3:
                street = parts[0]
                city = parts[1]
                st_match = re.match(r'([A-Z]{2})\s*\d*', parts[2].strip())
                if st_match:
                    state = st_match.group(1)
            elif len(parts) == 2:
                street = parts[0]
                st_match = re.match(r'([A-Z]{2})\s*\d*', parts[1].strip())
                if st_match:
                    state = st_match.group(1)
                else:
                    city = parts[1]
            
            brand = entry.get("brand_dba", "") or entry.get("classification", "")
            if not brand or not brand.strip():
                brand = "Pending"
            
            # Check fuzzy match against seen_addr_keys too
            addr_key = (_normalize_addr(street) + "|" +
                       _normalize_city(city) + "|" +
                       state.strip().upper())
            key_already_seen = False
            for existing_key in seen_addr_keys:
                existing_parts = existing_key.split("|")
                new_parts = addr_key.split("|")
                if len(existing_parts) == 3 and len(new_parts) == 3:
                    # Relax city matching: if street addresses match, consider same location
                    # (city names can differ: "LA PLACE" vs "LAPLACE")
                    state_match = (not existing_parts[2] or not new_parts[2] or existing_parts[2] == new_parts[2])
                    if _fuzzy_addr_match(existing_parts[0], new_parts[0]) and state_match:
                        key_already_seen = True
                        break
            
            if not key_already_seen:
                # Cross-reference SOV for property name only (NOT TIV — TIV is property-only)
                if sov_data and sov_data.get("locations"):
                    for sov_loc in sov_data["locations"]:
                        if _fuzzy_addr_match(_normalize_addr(street), _normalize_addr(sov_loc.get("address", ""))):
                            # Get name from SOV if brand is generic
                            if brand in ("Pending", "") or brand == entry.get("classification", ""):
                                _cn = (sov_loc.get("corporate_name", "") or "").strip()
                                _db = (sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "") or "").strip()
                                if _cn and _db:
                                    brand = f"{_cn} - {_db}"
                                elif _db:
                                    brand = _db
                                elif _cn:
                                    brand = _cn
                            break
                master_locations.append({
                    "name": brand,
                    "address": street,
                    "city": city,
                    "state": state,
                    "tiv": 0,  # TIV only comes from property SOV, never from GL
                    "on_property": _is_on_property(addr_key),
                    "on_liability": True,
                })
                seen_addr_keys.add(addr_key)
    
    # Fourth: Extract locations from GL forms_endorsements (e.g., CG 21 44 designated premises)
    # These forms often list ALL covered locations with full addresses
    gl_forms = gl_cov.get("forms_endorsements", []) if isinstance(gl_cov, dict) else []
    for form in gl_forms:
        if not isinstance(form, dict):
            continue
        desc = (form.get("description", "") or "").upper()
        # Look for designated premises forms that contain address lists
        if not any(kw in desc for kw in ["DESIGNATED PREMISES", "CG 21 44", "CG2144", "NXLL110", "NXLL 110", "LIMITATION OF COVERAGE"]):
            continue
        # Try to extract addresses from the description text
        # Format: "1) 4285 Highway 51, LaPlace, LA 70068" or similar numbered lists
        addr_pattern = re.findall(r'\d+\)\s*(.+?)(?=\s*\d+\)|$)', desc, re.DOTALL)
        if not addr_pattern:
            # Try semicolon or newline separated
            addr_pattern = [a.strip() for a in re.split(r'[;\n]', desc) if re.search(r'\d+\s+\w+', a.strip())]
        for raw_addr in addr_pattern:
            raw_addr = raw_addr.strip().rstrip(',')
            if not raw_addr or len(raw_addr) < 5:
                continue
            addr_norm = _normalize_addr(raw_addr)
            # Check if already in master list
            already_exists = False
            for ml in master_locations:
                if _fuzzy_addr_match(addr_norm, _normalize_addr(ml.get("address", ""))):
                    ml["on_liability"] = True
                    already_exists = True
                    break
            if not already_exists:
                parts = [p.strip() for p in raw_addr.split(",")]
                street = parts[0] if parts else raw_addr
                city = ""
                state = ""
                if len(parts) >= 3:
                    city = parts[1]
                    st_m = re.match(r'([A-Z]{2})\s*\d*', parts[2].strip().upper())
                    if st_m: state = st_m.group(1)
                elif len(parts) == 2:
                    st_m = re.match(r'([A-Z]{2})\s*\d*', parts[1].strip().upper())
                    if st_m:
                        state = st_m.group(1)
                    else:
                        city = parts[1]
                # Try to find name from SOV data
                loc_name = "Pending"
                if sov_data and sov_data.get("locations"):
                    for sov_loc in sov_data["locations"]:
                        if _fuzzy_addr_match(_normalize_addr(street), _normalize_addr(sov_loc.get("address", ""))):
                            # Use Corporate Name - DBA format
                            _cn = (sov_loc.get("corporate_name", "") or "").strip()
                            _db = (sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "") or "").strip()
                            if _cn and _db:
                                loc_name = f"{_cn} - {_db}"
                            elif _db:
                                loc_name = _db
                            elif _cn:
                                loc_name = _cn
                            if not city and sov_loc.get("city"): city = sov_loc["city"]
                            if not state and sov_loc.get("state"): state = sov_loc["state"]
                            break
                addr_key = (_normalize_addr(street) + "|" + _normalize_city(city) + "|" + state.strip().upper())
                key_already_seen = False
                for existing_key in seen_addr_keys:
                    ep = existing_key.split("|")
                    np = addr_key.split("|")
                    if len(ep) == 3 and len(np) == 3:
                        if _fuzzy_addr_match(ep[0], np[0]) and ep[2] == np[2]:
                            key_already_seen = True
                            break
                if not key_already_seen:
                    master_locations.append({
                        "name": loc_name,
                        "address": street,
                        "city": city,
                        "state": state,
                        "tiv": 0,
                        "on_property": _is_on_property(addr_key),
                        "on_liability": True,
                    })
                    seen_addr_keys.add(addr_key)
    
    # Fifth: Add GL designated_premises entries not yet in master list
    # These are the primary GL location list — may have addresses the other passes missed
    for dp_addr in designated_premises:
        if not isinstance(dp_addr, str) or not dp_addr.strip() or len(dp_addr.strip()) < 5:
            continue
        dp_addr = dp_addr.strip()
        dp_addr_norm = _normalize_addr(dp_addr)
        # Check if already in master list
        already_exists = False
        for ml in master_locations:
            if _fuzzy_addr_match(dp_addr_norm, _normalize_addr(ml.get("address", ""))):
                ml["on_liability"] = True  # Ensure liability checkmark
                already_exists = True
                break
        if not already_exists:
            parts = [p.strip() for p in dp_addr.split(",")]
            street = parts[0] if parts else dp_addr
            city = ""
            state = ""
            if len(parts) >= 3:
                city = parts[1]
                st_m = re.match(r'([A-Z]{2})\s*\d*', parts[2].strip().upper())
                if st_m: state = st_m.group(1)
            elif len(parts) == 2:
                st_m = re.match(r'([A-Z]{2})\s*\d*', parts[1].strip().upper())
                if st_m:
                    state = st_m.group(1)
                else:
                    city = parts[1]
            # Cross-reference SOV for name
            loc_name = "Pending"
            if sov_data and sov_data.get("locations"):
                for sov_loc in sov_data["locations"]:
                    if _fuzzy_addr_match(_normalize_addr(street), _normalize_addr(sov_loc.get("address", ""))):
                        _cn = (sov_loc.get("corporate_name", "") or "").strip()
                        _db = (sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "") or "").strip()
                        if _cn and _db:
                            loc_name = f"{_cn} - {_db}"
                        elif _db:
                            loc_name = _db
                        elif _cn:
                            loc_name = _cn
                        if not city and sov_loc.get("city"): city = sov_loc["city"]
                        if not state and sov_loc.get("state"): state = sov_loc["state"]
                        break
            addr_key = (_normalize_addr(street) + "|" + _normalize_city(city) + "|" + state.strip().upper())
            key_already = False
            for ek in seen_addr_keys:
                ep = ek.split("|")
                np = addr_key.split("|")
                if len(ep) == 3 and len(np) == 3 and _fuzzy_addr_match(ep[0], np[0]):
                    state_ok = (not ep[2] or not np[2] or ep[2] == np[2])
                    if state_ok:
                        key_already = True
                        break
            if not key_already:
                master_locations.append({
                    "name": loc_name,
                    "address": street,
                    "city": city,
                    "state": state,
                    "tiv": 0,
                    "on_property": _is_on_property(addr_key),
                    "on_liability": True,
                })
                seen_addr_keys.add(addr_key)

    # Normalize ALL CAPS text in location data to title case
    # Enforce SOV cross-check: locations missing from the GL schedule never get a liability check
    if _gl_missing_loc_keys:
        for _ml in master_locations:
            _mlk = (_normalize_addr(_ml.get("address", "")) + "|" +
                    _normalize_city(_ml.get("city", "")) + "|" +
                    _normalize_state(_ml.get("state", "")))
            if _mlk in _gl_missing_loc_keys or _gl_not_listed(_mlk):
                _ml["on_liability"] = False
    if _gl_sched_rows:
        for _ml in master_locations:
            _ml["on_liability"] = _on_gl_schedule(_normalize_addr(_ml.get("address", "")),
                                                  _normalize_state(_ml.get("state", "")))
    for ml in master_locations:
        if ml["name"] and ml["name"] == ml["name"].upper() and len(ml["name"]) > 2:
            ml["name"] = _proper_case(ml["name"])
        if ml["address"] and ml["address"] == ml["address"].upper():
            ml["address"] = _proper_case(ml["address"])
        if ml["city"] and ml["city"] == ml["city"].upper() and len(ml["city"]) > 2:
            ml["city"] = _proper_case(ml["city"])
        # Strip trailing ", United States" / ", USA" suffixes from address fields
        ml["address"] = _strip_country_suffix(ml["address"])
        ml["city"] = _strip_country_suffix(ml["city"])
    
    if master_locations:
        CHECK = "\u2713"  # Unicode checkmark
        DASH = "\u2014"   # Em-dash for missing coverage (rendered in RED)
        headers = ["#", "Property Name", "Address", "City", "ST", "TIV", "Property", "Liability"]
        rows = []
        total_tiv = 0
        # Track which rows have missing coverages for RED formatting
        missing_property_rows = []  # row indices (0-based in rows list)
        missing_liability_rows = []
        
        for i, loc in enumerate(master_locations, 1):
            tiv_val = loc["tiv"] or 0
            total_tiv += tiv_val
            # Property checkmark: explicit address match, OR property-covers-all fallback with TIV > 0
            # This prevents GL-only locations (no TIV) from getting a false property checkmark
            prop_cell = CHECK if (loc["on_property"] or (_property_covers_all and (loc["tiv"] or 0) > 0)) else DASH
            liab_cell = CHECK if loc["on_liability"] else DASH
            if not loc["on_property"]:
                missing_property_rows.append(len(rows))  # current row index
            if not loc["on_liability"]:
                missing_liability_rows.append(len(rows))
            rows.append([
                str(i),
                loc["name"],
                loc["address"],
                loc["city"],
                loc["state"],
                fmt_currency(tiv_val) if tiv_val else "",
                prop_cell,
                liab_cell,
            ])
        
        # Add totals row
        rows.append([
            "", "Total", "", "", "",
            fmt_currency(total_tiv) if total_tiv else "",
            "", ""
        ])
        
        L = WD_ALIGN_PARAGRAPH.LEFT
        C = WD_ALIGN_PARAGRAPH.CENTER
        R = WD_ALIGN_PARAGRAPH.RIGHT
        table = create_styled_table(doc, headers, rows,
                          col_widths=[0.3, 1.5, 1.6, 0.9, 0.3, 1.0, 0.7, 0.7],
                          header_size=8, body_size=8,
                          header_alignments={0: L, 1: L, 2: L, 3: L, 4: L, 5: R, 6: C, 7: C},
                          col_alignments={5: R, 6: C, 7: C})
        
        # Color the Property and Liability indicator cells based on their actual content,
        # not based on which row index was tracked as "missing". Content-based coloring is
        # robust against any upstream data-flag inconsistency: a CHECK is always shown in
        # green (matches the legend below) and a DASH is always shown in bold red.
        RED = RGBColor(0xCC, 0x00, 0x00)
        GREEN = RGBColor(0x00, 0x80, 0x00)
        # Iterate over data rows only (skip header row 0 and TOTAL row at the bottom)
        for ri in range(1, len(table.rows) - 1):
            for ci in (6, 7):  # Property, Liability columns
                cell = table.rows[ri].cells[ci]
                _cell_text = cell.text.strip()
                if _cell_text == DASH:
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.color.rgb = RED
                            run.font.bold = True
                elif _cell_text == CHECK:
                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.color.rgb = GREEN
                            run.font.bold = True
        
        # Legend
        add_formatted_paragraph(doc, "", size=4)
        legend_p = doc.add_paragraph()
        legend_p.paragraph_format.space_before = Pt(2)
        legend_p.paragraph_format.space_after = Pt(2)
        run_check = legend_p.add_run("\u2713")
        run_check.font.size = Pt(8)
        run_check.font.color.rgb = RGBColor(0x00, 0x80, 0x00)  # Green
        run_text = legend_p.add_run(" = Covered     ")
        run_text.font.size = Pt(8)
        run_text.font.color.rgb = CHARCOAL
        run_dash = legend_p.add_run(DASH)
        run_dash.font.size = Pt(8)
        run_dash.font.color.rgb = RED
        run_dash.font.bold = True
        run_text2 = legend_p.add_run(" = Not Currently Quoted")
        run_text2.font.size = Pt(8)
        run_text2.font.color.rgb = CHARCOAL
        
        # Add note about SOV
        if sov_data and sov_data.get("locations"):
            add_formatted_paragraph(doc, "", size=6)
            add_formatted_paragraph(doc, "See attached Statement of Values for complete property details.",
                                  size=9, italic=True, color=CHARCOAL)

        # SOV cross-check: coverage-gap callout for locations missing from the GL quote
        if _missing_liability_details:
            add_formatted_paragraph(doc, "", size=6)
            _gl_carrier_name = (gl_cov.get("carrier", "") or "").strip() or "the General Liability carrier"
            if carrier_names.active():
                _gl_carrier_name = "General Liability carrier's"
            _warn_p = doc.add_paragraph()
            _warn_p.paragraph_format.space_before = Pt(4)
            _warn_p.paragraph_format.space_after = Pt(2)
            _wr = _warn_p.add_run("\u26A0 Coverage Gap \u2014 General Liability: ")
            _wr.font.size = Pt(9)
            _wr.font.bold = True
            _wr.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
            _names = "; ".join(
                " ".join(p for p in [
                    (d["name"] or "Location").strip(),
                    "(" + ", ".join(x for x in [d["address"], d["city"], d["state"]] if x) + ")"
                ] if p)
                for d in _missing_liability_details)
            _wr2 = _warn_p.add_run(
                f"The following location(s) appear on the Statement of Values but were NOT found on "
                f"the {_gl_carrier_name} liability rating schedule: {_names}. Confirm GL coverage "
                f"for these location(s) with the carrier before binding.")
            _wr2.font.size = Pt(9)
            _wr2.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
    else:
        add_formatted_paragraph(doc, "Location schedule to be confirmed.", size=11)


# ─────────────────────────────────────────────────────────────────────────────
# HotelBound (RT Specialty / Lloyd's) property blocks — data comes from
# hotelbound_quote.apply_hotelbound_to_data(); the quote supersedes the SOV.
# ─────────────────────────────────────────────────────────────────────────────
def _hb_header(doc, text):
    """Subsection header that stays with the table/paragraph that follows it."""
    p = add_subsection_header(doc, text)
    p.paragraph_format.keep_with_next = True
    return p


def _render_hotelbound_property_blocks(doc, cov, hb):
    """Premium & Fees table + Schedule of Insured Values by location and building."""
    L = WD_ALIGN_PARAGRAPH.LEFT
    R = WD_ALIGN_PARAGRAPH.RIGHT
    C = WD_ALIGN_PARAGRAPH.CENTER

    # ── Premium & Fees (all-in Total Policy Cost) ─────────────────────────
    items = cov.get("premium_breakdown") or []
    total = cov.get("total_premium") or hb.get("total_policy_cost") or 0
    if items or total:
        _hb_header(doc, "Premium & Fees")
        rows = []
        for it in items:
            if not isinstance(it, dict):
                continue
            amt = it.get("amount", 0) or 0
            rows.append([it.get("label", ""), fmt_currency_cents(amt) if amt else "$0.00"])
        if hb.get("terrorism_included"):
            rows.append(["Terrorism", "Included in premium"])
        rows.append(["Total Policy Cost", fmt_currency_cents(total) if total else "—"])
        tbl = create_styled_table(doc, ["Item", "Amount"], rows, col_widths=[5.0, 2.5],
                                  header_size=10, body_size=10,
                                  header_alignments={0: L, 1: R}, col_alignments={1: R})
        last = tbl.rows[-1]
        for cell in last.cells:
            set_cell_shading(cell, ELECTRIC_BLUE_HEX)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.bold = True
                    run.font.color.rgb = WHITE
        _fee_bits = []
        if hb.get("program_brokerage_fee"):
            _fee_bits.append(f"program brokerage fee of {fmt_currency(hb['program_brokerage_fee'])}")
        if hb.get("association_fee"):
            _fee_bits.append(f"HotelBound Association fee of {fmt_currency(hb['association_fee'])}")
        note = ("The Total Policy Cost is the amount payable and includes the non-admitted premium, "
                "state surplus lines tax and stamping fee, and all program fees")
        if _fee_bits:
            note += " (" + " and ".join(_fee_bits) + ")"
        note += ". Program fees are fully earned at binding — see Minimum Earned Premium & Fully Earned Fees below."
        add_formatted_paragraph(doc, note, size=9, italic=True, color=CHARCOAL, space_before=4, space_after=6)

    # ── Schedule of Insured Values by location / building ─────────────────
    cbl = [c for c in (cov.get("coverage_by_location") or []) if isinstance(c, dict)]
    if cbl:
        _hb_header(doc, "Schedule of Insured Values")
        add_formatted_paragraph(doc,
            "Values below are per the HotelBound quote and are scheduled per location subject to the "
            "Scheduled Limits Per Location (100% margin clause) endorsement: recovery at any one location is "
            "capped at the values shown for that location.",
            size=9, italic=True, color=CHARCOAL, space_after=6)
        headers = ["#", "Location / Building", "Yr Built · Constr. · Sprk · Units · Sq Ft", "Building", "Contents", "Business Income", "TIV"]
        rows = []
        t_b = t_c = t_bi = t_t = 0.0
        for c in cbl:
            addr = f"{c.get('street') or ''}, {c.get('city') or ''}, {c.get('state') or ''} {c.get('zip') or ''}".strip(", ")
            county = c.get("county") or ""
            flood = c.get("flood_zone") or ""
            loc_txt = addr
            extras = []
            if county:
                extras.append(f"{county} County")
            if flood:
                extras.append(f"Flood Zone {flood}")
            if extras:
                loc_txt += "\n" + " · ".join(extras)
            spr = {"Y": "Sprinklered", "N": "Non-sprinklered", "P": "Partially sprinklered"}.get(
                str(c.get("sprinklered") or "").upper(), "")
            attrs = [x for x in [
                str(c.get("year_built") or ""),
                c.get("construction") or "",
                spr,
                f"{c['num_units']} units" if c.get("num_units") else "",
                f"{int(c['sqft']):,} sq ft" if c.get("sqft") else "",
            ] if x]
            b = float(c.get("building_value_num") or _parse_currency(c.get("building_value")) or 0)
            cv = float(c.get("bpp_value_num") or _parse_currency(c.get("bpp_value")) or 0)
            bi = float(c.get("bi_value_num") or _parse_currency(c.get("business_income")) or 0)
            tv = float(c.get("tiv_num") or _parse_currency(c.get("tiv")) or 0)
            t_b += b; t_c += cv; t_bi += bi; t_t += tv
            rows.append([
                str(c.get("label") or c.get("premise") or ""),
                loc_txt,
                " · ".join(attrs),
                fmt_currency(b), fmt_currency(cv), fmt_currency(bi), fmt_currency(tv),
            ])
        rows.append(["", "Total", "", fmt_currency(t_b), fmt_currency(t_c), fmt_currency(t_bi), fmt_currency(t_t)])
        tbl = create_styled_table(doc, headers, rows,
                                  col_widths=[0.4, 2.3, 1.5, 0.85, 0.8, 0.85, 0.8],
                                  header_size=8, body_size=8,
                                  header_alignments={0: C, 1: L, 2: L, 3: C, 4: C, 5: C, 6: C},
                                  col_alignments={0: C, 3: C, 4: C, 5: C, 6: C})
        last = tbl.rows[-1]
        for cell in last.cells:
            set_cell_shading(cell, ELECTRIC_BLUE_HEX)
            for p in cell.paragraphs:
                for run in p.runs:
                    run.font.bold = True
                    run.font.color.rgb = WHITE
        add_formatted_paragraph(doc,
            "Construction per ISO code on the quote (1 Frame, 2 Joisted Masonry, 3 Non-Combustible, "
            "4 Masonry Non-Combustible, 5 Modified Fire Resistive, 6 Fire Resistive). A Unit of Insurance with no "
            "dollar value on the statement of values has no coverage for a loss involving that unit.",
            size=8, italic=True, color=CHARCOAL, space_before=4, space_after=6)


def _render_hotelbound_deductibles(doc, cov, deductibles):
    """Deductibles reduced to the clauses that apply to the scheduled locations."""
    L = WD_ALIGN_PARAGRAPH.LEFT
    _hb_header(doc, "Deductibles")
    # distinct locations across all rows
    _all_locs = []
    for d in deductibles:
        if isinstance(d, dict):
            for a in d.get("applies_to") or []:
                if a not in _all_locs:
                    _all_locs.append(a)
    show_applies = len(_all_locs) > 1
    rows = []
    for d in deductibles:
        if not isinstance(d, dict):
            rows.append([str(d), ""] + ([""] if show_applies else []))
            continue
        desc = d.get("description") or d.get("type") or ""
        amt = d.get("amount") or ""
        row = [desc, amt]
        if show_applies:
            ap = d.get("applies_to") or []
            row.append("All scheduled locations" if (ap and len(ap) == len(_all_locs)) else "\n".join(ap))
        rows.append(row)
    if show_applies:
        create_styled_table(doc, ["Peril", "Deductible", "Applies To"], rows,
                            col_widths=[2.4, 3.0, 2.1], header_size=10, body_size=9,
                            header_alignments={0: L, 1: L, 2: L})
    else:
        create_styled_table(doc, ["Peril", "Deductible"], rows,
                            col_widths=[3.0, 4.5], header_size=10, body_size=9,
                            header_alignments={0: L, 1: L})
    for note in cov.get("deductible_notes") or []:
        add_formatted_paragraph(doc, note, size=9, italic=True, color=CHARCOAL, space_before=4, space_after=2)


def _render_hotelbound_earned_premium(doc, cov, hb):
    """Fully earned fees + minimum earned premium disclosure for the HotelBound program."""
    _hb_header(doc, "Minimum Earned Premium & Fully Earned Fees")
    RED = RGBColor(0xCC, 0x00, 0x00)
    lines = [l for l in (cov.get("earned_premium_disclosure") or []) if l]
    for i, line in enumerate(lines):
        # The RT program brokerage fee sentence is the one clients most often miss — bold red.
        is_fee = i == 0 and ("brokerage fee" in line.lower())
        add_formatted_paragraph(doc, line, size=9 if not is_fee else 10,
                                bold=is_fee, color=RED if is_fee else CLASSIC_BLUE,
                                space_before=2, space_after=4)
    tier_locs = hb.get("tier_locations") or []
    if tier_locs:
        add_formatted_paragraph(doc,
            "Tier One / Tier Two locations on this schedule subject to the June 1 – November 30 "
            "minimum earned premium condition: " + "; ".join(tier_locs) + ".",
            size=9, italic=True, color=CHARCOAL, space_before=2, space_after=4)


def generate_hotelbound_shared_limits(doc, data):
    """Shared Capacity & Dedicated Limits Disclosure page — required whenever the property
    placement is a HotelBound quote through RT Specialty (Stefan, Sep 2026)."""
    cov = (data.get("coverages") or {}).get("property") or {}
    hb = cov.get("hotelbound") if isinstance(cov.get("hotelbound"), dict) else None
    if not hb or not hb.get("detected"):
        return
    sl = hb.get("shared_limits") or {}
    prog = sl.get("program_limit") or 400000000
    ded_cap = sl.get("dedicated_cap") or 100000000
    agg = sl.get("aggregate_layer_per_occurrence") or 500000
    agg_ins = sl.get("aggregate_layer_insurer") or "Navigators Specialty Insurance Company"
    tpa = sl.get("aggregate_layer_tpa") or "McLarens"
    margin = sl.get("margin_clause") or "100%"
    eoc_limit = hb.get("program_limit") or hb.get("tiv") or 0
    am_best = sl.get("min_am_best") or "A-8"

    add_page_break(doc)
    add_section_header(doc, "Shared Capacity & Dedicated Limits Disclosure")
    add_formatted_paragraph(doc,
        "The property coverage proposed is provided through the HotelBound Insurance Program, a master policy "
        "program in which many hotel owners (Members) are insured under shared master policies. Each Member "
        "receives an Evidence of Coverage (EOC) rather than a stand-alone policy. Because the program limits are "
        "shared, HUB International is required to explain how limits work before you bind. The points below "
        "summarize the Shared Capacity and Dedicated Limits Disclosure, the Aggregate Layer Disclosure Endorsement "
        "and the Scheduled Limits Per Location endorsement attached to the quote; the full disclosure text will be "
        "attached to your EOC and governs.",
        size=10, space_after=10)

    _hb_header(doc, "How the Limits Work")
    L = WD_ALIGN_PARAGRAPH.LEFT
    rows = [
        ["Your Limit of Liability (EOC)",
         (fmt_currency(eoc_limit) + " any one Occurrence, scheduled per location") if eoc_limit else "Per quote"],
        ["Program shared limit",
         f"{fmt_currency(prog)} per Occurrence under the master policies, shared by ALL Members and insureds "
         "in the program. Program sublimits and aggregate sublimits (Flood, Earth Movement, Terrorism) are also shared."],
        ["Dedicated limit",
         f"A dedicated limit equal to your EOC Limit of Liability, not to exceed {fmt_currency(ded_cap)}, is reserved "
         "for you alone. It sits excess of, and in addition to, the shared limits and responds only if the shared "
         "limits are insufficient to indemnify you. Flood, Earth Movement and Terrorism aggregates are NOT increased "
         "by the dedicated limit."],
        ["Aggregate Layer",
         f"The first {fmt_currency(agg)} per Occurrence (excess of your deductible) is paid from a segregated "
         f"account insured by {agg_ins} and administered by {tpa}, funded by a portion of every Member's premium. "
         "That portion of your premium is 100% earned. If the account is exhausted, the primary and excess layers "
         "respond excess of your deductible as if the Aggregate Layer never existed."],
        ["Scheduled limits per location",
         f"Recovery for buildings, contents and time element at any one location is capped at the values shown on "
         f"the Schedule of Insured Values for that location (margin clause {margin}). If no Business Income value is "
         "scheduled for a location, there is no time element coverage there."],
        ["Reinstatement",
         "Per-Occurrence limits reinstate automatically for subsequent Occurrences. Aggregate limits (Flood, "
         "Earthquake, Terrorism) do not reinstate within the policy term."],
        ["Insurers",
         "The participating insurers and their shares may change during the term or at renewal without prior notice; "
         f"all other EOC terms remain unchanged and every insurer will carry a minimum AM Best rating of {am_best}."],
    ]
    create_styled_table(doc, ["Item", "What it means for you"], rows, col_widths=[2.0, 5.5],
                        header_size=10, body_size=9, header_alignments={0: L, 1: L})

    add_subsection_header(doc, "What This Means in a Large Loss")
    add_formatted_paragraph(doc,
        "If one event (for example a regional hurricane or hailstorm) damages the property of more than one Member, "
        "the shared per-Occurrence and aggregate limits are divided among all affected Members in proportion to their "
        "covered loss. Your dedicated limit then responds to the balance of your covered loss, up to your EOC limit. "
        "Even so, if total insured values exceed the dedicated limit cap and a single Occurrence loss exceeds that cap, "
        "the combination of your proportional share of the shared limits and your dedicated limit could be insufficient "
        "to fully indemnify you.",
        size=10, space_after=8)
    add_formatted_paragraph(doc,
        "Prompt claim reporting matters more under a shared-limits program than under a stand-alone policy: a delay "
        "in reporting relative to other Members could reduce your recovery. All claims are reported to the program's "
        "third-party adjuster named on the quote, and all loss measurement and coverage determinations are made by the "
        "insurers, with payment issued by the insurers or the program's claims administrator.",
        size=10, space_after=8)

    add_subsection_header(doc, "HUB Recommendation")
    add_formatted_paragraph(doc,
        "The shared-limits structure is what allows the HotelBound program to offer its pricing, all-risk manuscript "
        "form and included equipment breakdown to individual hotel owners; the trade-off is described above. If your "
        "lender or franchisor requires a stand-alone per-occurrence limit dedicated solely to your property, or if your "
        "portfolio's total insured value approaches the dedicated limit cap, please tell your HUB service team before "
        "binding so we can quote a stand-alone alternative for comparison.",
        size=10, space_after=10)
    add_callout_box(doc,
        "By signing the Confirmation to Bind, the insured acknowledges receipt of this summary and of the Shared "
        "Capacity and Dedicated Limits Disclosure, the Aggregate Layer Disclosure Endorsement and the Scheduled Limits "
        "Per Location endorsement contained in the HotelBound quote, and accepts that limits are provided on a shared basis.")


# What an optional line can carry and still be only an indication: who and how much (its row
# under Recommended Optional Coverages) and housekeeping. Anything else with content is quote
# detail - limits, deductibles, forms, exposures, a policy period.
_OPTIONAL_INDICATION_KEYS = frozenset((
    "carrier", "premium", "total_premium", "taxes_fees", "surplus_lines_tax", "stamping_fee",
    "broker_fee", "policy_fee", "fees", "optional", "carrier_admitted", "am_best_rating",
    "policy_number", "expiring_premium", "premium_check", "wholesaler",
))
_BLANK_WORDS = ("", "n/a", "na", "none", "tbd", "-", "—")


def _has_content(value):
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, str):
        return value.strip().lower() not in _BLANK_WORDS
    if isinstance(value, (int, float)):
        return bool(value)
    if isinstance(value, dict):
        return any(_has_content(v) for v in value.values())
    if isinstance(value, (list, tuple, set)):
        return any(_has_content(v) for v in value)
    return True


def _is_optional_placeholder(cov):
    """True for a coverage ticked Optional that is only a premium indication, with no quote
    behind it. It is listed under Recommended Optional Coverages and gets no section of its own
    (Stefan, Dec 22 2026: optional coverages show quotes, not placeholders). An optional
    coverage read from a quote keeps its section."""
    if not isinstance(cov, dict) or not cov.get("optional"):
        return False
    return not any(_has_content(v) for k, v in cov.items()
                   if k not in _OPTIONAL_INDICATION_KEYS and not str(k).startswith("_"))


_OPEN_PERIOD_RE = re.compile(r"\bT\.?B\.?[DA]\.?\b|\bto be (?:determined|advised|confirmed|agreed)\b|\bnot (?:yet )?(?:stated|determined|set)\b",
                             re.IGNORECASE)


def generate_coverage_section(doc, data, coverage_key, display_name):
    """Generate a coverage section (Property, GL, Umbrella, WC, Auto)."""
    # Standard crime insuring clause names (fallback when GPT extraction is incomplete)
    STANDARD_CRIME_CLAUSES = [
        "Employee Theft",
        "Forgery or Alteration",
        "Inside the Premises - Theft of Money and Securities",
        "Inside the Premises - Robbery or Safe Burglary of Other Property",
        "Outside the Premises",
        "Computer and Funds Transfer Fraud",
        "Money Orders and Counterfeit Money",
        "Client's Property",
        "Identity Fraud Expense",
        "Social Engineering Fraud",
        "Impersonation Fraud",
        "Erroneous Payments",
        "Investigation Expenses",
    ]

    coverages = data.get("coverages", {})
    cov = coverages.get(coverage_key)
    if not cov:
        return
    
    # Skip phantom coverage sections with no meaningful data
    carrier = cov.get("carrier", "") or ""
    premium = cov.get("premium", 0) or 0
    total_premium = cov.get("total_premium", 0) or 0
    limits = cov.get("coverage_limits", []) or []
    if not carrier.strip() and not premium and not total_premium and not limits:
        logger.info(f"Skipping phantom coverage section: {coverage_key} (no carrier, premium, or limits)")
        return
    if _is_optional_placeholder(cov):
        logger.info(f"Optional coverage {coverage_key} is a premium indication with no quote detail: "
                    f"listed under Recommended Optional Coverages, no section")
        return
    
    add_page_break(doc)
    add_section_header(doc, display_name)
    
    # Coverage Summary table
    carrier = _clean_carrier_name(cov.get("carrier", "N/A"))
    admitted = "Admitted" if cov.get("carrier_admitted", True) else "Non-Admitted"
    am_best = cov.get("am_best_rating", "N/A")
    # Fallback to lookup table if not provided in quote
    if not am_best or am_best == "N/A":
        looked_up = lookup_am_best(carrier)
        if looked_up:
            am_best = looked_up
    
    add_subsection_header(doc, "Coverage Summary")
    
    carrier_rows = [
        ["Carrier", carrier],
        ["Admitted Status", admitted],
        ["AM Best Rating", am_best],
    ]
    if carrier_names.active():
        carrier_rows = carrier_rows[1:]           # carrier names are left off this proposal
    
    # Add wholesaler if present
    if cov.get("wholesaler") and not carrier_names.active():
        carrier_rows.append(["Wholesaler", cov["wholesaler"]])
    
    # Add policy form if present
    if cov.get("policy_form"):
        carrier_rows.append(["Policy Form", cov["policy_form"]])
    
    # Add policy period if present
    # A period the quote leaves open is not printed (Beazley, Dec 22 2026). The model words it
    # differently from run to run: "From: (TBD) To: (TBD)" at 3:14 pm, "12 months; From: (TBD)
    # To: (TBD)" at 3:28 pm, so the test is the open marker, not the absence of a number.
    _pp = str(cov.get("policy_period") or "").strip()
    if _pp and re.search(r"\d", _pp) and not _OPEN_PERIOD_RE.search(_pp):
        carrier_rows.append(["Policy Period", _pp])

    # Program-template rows (program_templates.py: Starr property / PartnerRe umbrella)
    for _sr in (cov.get("summary_rows") or []):
        if isinstance(_sr, dict) and str(_sr.get("label") or "").strip() and str(_sr.get("value") or "").strip():
            carrier_rows.append([str(_sr["label"]).strip(), str(_sr["value"]).strip()])
    
    # Add layer description for excess property
    layer_desc = cov.get("layer_description", "")
    if layer_desc and coverage_key in ("excess_property", "excess_property_2"):
        carrier_rows.append(["Layer", layer_desc])
    
    # HotelBound program rows (deterministic parser output — see hotelbound_quote.py)
    _hb = cov.get("hotelbound") if isinstance(cov.get("hotelbound"), dict) else None
    if _hb and _hb.get("detected"):
        carrier_rows.append(["Program", "HotelBound Insurance Program — shared-limits master policy "
                                        "(see Shared Capacity & Dedicated Limits Disclosure)"])
        if _hb.get("program_limit"):
            _fe = _hb.get("coverage_type_text") or ""
            _fe_note = (" (Flood and Earth Movement excluded)" if "excluding flood" in _fe.lower()
                        else " (Flood and Earth Movement per quote)")
            carrier_rows.append(["Program Limit of Liability",
                                 f"{fmt_currency(_hb['program_limit'])} any one Occurrence{_fe_note}"])
        if _hb.get("coverage_type_text"):
            carrier_rows.append(["Coverage Basis", _hb["coverage_type_text"]])
        carrier_rows.append(["Terrorism", "Included — premium included in the Total Policy Cost"
                             if _hb.get("terrorism_included") else (_hb.get("terrorism") or "See quote")])
        if _hb.get("valuation"):
            carrier_rows.append(["Valuation", "; ".join(_hb["valuation"])])
        if _hb.get("monthly_limit_of_indemnity"):
            carrier_rows.append(["Business Income Monthly Limit of Indemnity",
                                 f"{_hb['monthly_limit_of_indemnity']} of the scheduled BI value in any 30 consecutive days"])

    # Add TIV if present (for property coverages)
    tiv = cov.get("tiv", "")
    if tiv and coverage_key in ("property", "excess_property", "excess_property_2"):
        carrier_rows.append(["Total Insured Value", tiv])
    
    # Add GL deductible if present
    gl_ded = cov.get("gl_deductible", "")
    if gl_ded and gl_ded not in ("$0", "None", "N/A", "", "0"):
        carrier_rows.append(["Deductible", gl_ded])
    
    # Add defense basis if present
    defense = cov.get("defense_basis", "")
    if defense and defense not in ("N/A", ""):
        carrier_rows.append(["Defense Basis", defense])

    # Claims-made / EPLI details (Patch Y): defense provisions, continuity date,
    # prior & pending proceeding date, extended reporting period. Rendered for
    # ANY coverage that carries these fields (EPLI, D&O, fiduciary, cyber).
    for _cm_key, _cm_label in (("defense_provisions", "Defense Provisions"),
                               ("continuity_date", "Continuity Date"),
                               ("prior_pending_date", "Prior & Pending Proceeding Date"),
                               ("extended_reporting_period", "Extended Reporting Period")):
        _cm_val = cov.get(_cm_key, "")
        if isinstance(_cm_val, dict):
            _cm_val = "; ".join(f"{k}: {v}" for k, v in _cm_val.items() if v)
        elif isinstance(_cm_val, list):
            _cm_val = "; ".join(str(x) for x in _cm_val if x)
        if isinstance(_cm_val, str):
            _cm_val = _cm_val.strip()
            if _cm_val and _cm_val.upper() not in ("N/A", "NONE", "NOT APPLICABLE"):
                carrier_rows.append([_cm_label, _cm_val])

    L = WD_ALIGN_PARAGRAPH.LEFT
    create_styled_table(doc, ["Item", "Details"], carrier_rows, col_widths=[2.5, 5.0],
                       header_size=10, body_size=10,
                       header_alignments={0: L, 1: L})
    
    # Schedule of Values (Property) - prefer SOV data if available
    sov_data = data.get("sov_data")
    sov_from_quote = cov.get("schedule_of_values", [])
    sov_rendered = False
    if coverage_key == "property" and _hb and _hb.get("detected"):
        # The HotelBound quote supersedes any uploaded SOV / Excel for the property section.
        _render_hotelbound_property_blocks(doc, cov, _hb)
        sov_rendered = True
    elif coverage_key == "property" and sov_data and sov_data.get("locations"):
        # Use SOV spreadsheet data for detailed Schedule of Values
        add_subsection_header(doc, "Schedule of Values")
        sov_rendered = True
        # Prefer property SOV building-level data if available (from merged SOV)
        if sov_data.get("_property_sov") and sov_data["_property_sov"].get("locations"):
            _prop_sov = sov_data["_property_sov"]
            sov_locs = _prop_sov["locations"]
            totals = _prop_sov.get("totals", sov_data.get("totals", {}))
        else:
            sov_locs = sov_data["locations"]
            # Filter to only locations with TIV > 0 for the schedule of values
            sov_locs_with_tiv = [loc for loc in sov_locs if (loc.get("tiv", 0) or 0) > 0]
            if sov_locs_with_tiv:
                sov_locs = sov_locs_with_tiv
            totals = sov_data.get("totals", {})
        # Check if any location has "other_value" data (Sign, Pool, Other)
        has_other = any(loc.get("other_value", 0) for loc in sov_locs)
        if has_other:
            headers = ["#", "Location", "Building", "Contents", "Other", "BI/Rents", "TIV"]
        else:
            headers = ["#", "Location", "Building", "Contents", "BI/Rents", "TIV"]
        rows = []
        total_other = 0
        # Pre-compute building numbers: same-address buildings get N-1, N-2
        _addr_to_idxs = {}
        for _bi, _bl in enumerate(sov_locs):
            _bak = _normalize_addr(_bl.get("address", "")) + "|" + _normalize_city(_bl.get("city", ""))
            _addr_to_idxs.setdefault(_bak, []).append(_bi)
        _bldg_label = {}
        _loc_ctr = 0
        _done = set()
        for _bi in range(len(sov_locs)):
            if _bi in _done:
                continue
            _bak = _normalize_addr(sov_locs[_bi].get("address", "")) + "|" + _normalize_city(sov_locs[_bi].get("city", ""))
            grp = _addr_to_idxs[_bak]
            _loc_ctr += 1
            if len(grp) > 1:
                for _si, _gi in enumerate(grp, 1):
                    _bldg_label[_gi] = f"{_loc_ctr}-{_si}"
                    _done.add(_gi)
            else:
                _bldg_label[_bi] = str(_loc_ctr)
                _done.add(_bi)

        for i, loc in enumerate(sov_locs, 1):
            name = loc.get("dba") or loc.get("hotel_flag") or loc.get("corporate_name", "")
            if name and name == name.upper() and len(name) > 2:
                name = _proper_case(name)
            _addr = loc.get('address', '')
            _city = loc.get('city', '')
            if _addr and _addr == _addr.upper(): _addr = _proper_case(_addr)
            if _city and _city == _city.upper() and len(_city) > 2: _city = _proper_case(_city)
            _addr = _strip_country_suffix(_addr)
            _city = _strip_country_suffix(_city)
            addr = f"{_addr}, {_city}, {loc.get('state', '')}"
            loc_label = f"{name}\n{addr}" if name else addr
            other_val = loc.get("other_value", 0) or 0
            total_other += other_val
            if has_other:
                rows.append([
                    _bldg_label.get(i-1, str(i)),
                    loc_label,
                    fmt_currency(loc.get("building_value", 0)),
                    fmt_currency(loc.get("contents_value", 0)),
                    fmt_currency(other_val) if other_val else "\u2014",
                    fmt_currency(loc.get("bi_value", 0)),
                    fmt_currency(loc.get("tiv", 0))
                ])
            else:
                rows.append([
                    _bldg_label.get(i-1, str(i)),
                    loc_label,
                    fmt_currency(loc.get("building_value", 0)),
                    fmt_currency(loc.get("contents_value", 0)),
                    fmt_currency(loc.get("bi_value", 0)),
                    fmt_currency(loc.get("tiv", 0))
                ])
        # Add totals row
        if has_other:
            rows.append([
                "", "Total",
                fmt_currency(totals.get("building_value", 0)),
                fmt_currency(totals.get("contents_value", 0)),
                fmt_currency(total_other) if total_other else "",
                fmt_currency(totals.get("bi_value", 0)),
                fmt_currency(totals.get("tiv", 0))
            ])
            create_styled_table(doc, headers, rows,
                              col_widths=[0.3, 2.0, 1.1, 0.9, 0.8, 0.9, 1.1],
                              header_size=9, body_size=8,
                              col_alignments={2: WD_ALIGN_PARAGRAPH.CENTER, 3: WD_ALIGN_PARAGRAPH.CENTER,
                                             4: WD_ALIGN_PARAGRAPH.CENTER, 5: WD_ALIGN_PARAGRAPH.CENTER,
                                             6: WD_ALIGN_PARAGRAPH.CENTER})
        else:
            rows.append([
                "", "Total",
                fmt_currency(totals.get("building_value", 0)),
                fmt_currency(totals.get("contents_value", 0)),
                fmt_currency(totals.get("bi_value", 0)),
                fmt_currency(totals.get("tiv", 0))
            ])
            create_styled_table(doc, headers, rows,
                              col_widths=[0.3, 2.2, 1.2, 1.0, 1.0, 1.3],
                              header_size=9, body_size=8,
                              col_alignments={2: WD_ALIGN_PARAGRAPH.CENTER, 3: WD_ALIGN_PARAGRAPH.CENTER,
                                             4: WD_ALIGN_PARAGRAPH.CENTER, 5: WD_ALIGN_PARAGRAPH.CENTER})
    elif sov_from_quote:
        # Filter out non-property locations: any row with TIV <= $1 (effectively zero)
        # is excluded — these are typically liability-only locations that leak into
        # the property quote's SOV.
        # Filter to dict rows with non-zero TIV. Skip bare-string entries
        # (GPT occasionally returns these) so .get() doesn't blow up.
        _filtered_sov = [
            s for s in sov_from_quote
            if isinstance(s, dict) and _parse_currency(s.get("tiv", 0)) > 1
        ]
        if _filtered_sov:
            add_subsection_header(doc, "Schedule of Values")
            sov_rendered = True
            headers = ["Location", "Building", "Contents", "BI/Rents", "TIV"]
            rows = [[
                _strip_country_suffix(s.get("location", "")),
                fmt_currency(s.get("building", 0)),
                fmt_currency(s.get("contents", 0)),
                fmt_currency(s.get("business_income", 0)),
                fmt_currency(s.get("tiv", 0))
            ] for s in _filtered_sov]
            create_styled_table(doc, headers, rows,
                              col_widths=[2.0, 1.4, 1.2, 1.2, 1.2],
                              header_size=9, body_size=9)
    
    # Crime Insuring Clauses (3-column: Clause, Limit, Retention)
    insuring_clauses = cov.get("insuring_clauses", []) or cov.get("insuring_agreements", [])
    # For Crime: if no insuring_clauses but limits contain descriptions+retentions, use as clauses
    if coverage_key == "crime" and not insuring_clauses:
        _crime_limits = cov.get("limits", [])
        if _crime_limits and any(
            isinstance(lim, dict) and (lim.get("description") or lim.get("type"))
            and (lim.get("retention") or lim.get("deductible"))
            for lim in _crime_limits
        ):
            insuring_clauses = _crime_limits
    if coverage_key == "crime" and insuring_clauses:
        add_subsection_header(doc, "Insuring Clauses")
        headers = ["Insuring Clause", "Limit", "Retention"]
        rows = []
        clause_idx = 0
        for clause in insuring_clauses:
            if isinstance(clause, dict):
                # Use extracted description if available, otherwise use standard clause name
                clause_name = str(clause.get("description") or "").strip()
                if not clause_name and clause_idx < len(STANDARD_CRIME_CLAUSES):
                    clause_name = STANDARD_CRIME_CLAUSES[clause_idx]
                rows.append([
                    clause_name,
                    clause.get("limit", ""),
                    clause.get("retention", clause.get("deductible", ""))
                ])
            else:
                # Use standard clause name as fallback
                clause_name = str(clause).strip() if str(clause).strip() else (STANDARD_CRIME_CLAUSES[clause_idx] if clause_idx < len(STANDARD_CRIME_CLAUSES) else "")
                rows.append([clause_name, "", ""])
            clause_idx += 1
        L = WD_ALIGN_PARAGRAPH.LEFT
        R = WD_ALIGN_PARAGRAPH.RIGHT
        create_styled_table(doc, headers, rows, col_widths=[4.0, 1.5, 1.5],
                           header_size=10, body_size=9,
                           header_alignments={0: L, 1: R, 2: R},
                           col_alignments={1: R, 2: R})
    
    # Limits (non-crime coverages, or crime without insuring_clauses)
    limits = cov.get("limits", [])
    if limits and not (coverage_key == "crime" and insuring_clauses):
        # For Crime without insuring_clauses, show limits with retentions if available
        has_retention = coverage_key == "crime" and any(
            isinstance(lim, dict) and (lim.get("retention") or lim.get("deductible"))
            for lim in limits
        )
        if has_retention:
            add_subsection_header(doc, "Insuring Agreements / Limits of Insurance")
            headers = ["Insuring Agreement", "Limit", "Retention"]
            rows = []
            for lim in limits:
                if isinstance(lim, dict):
                    rows.append([
                        lim.get("description", "") or lim.get("type", ""),
                        lim.get("limit", "") or lim.get("amount", ""),
                        lim.get("retention", "") or lim.get("deductible", "")
                    ])
                else:
                    rows.append([str(lim), "", ""])
            L = WD_ALIGN_PARAGRAPH.LEFT
            R = WD_ALIGN_PARAGRAPH.RIGHT
            create_styled_table(doc, headers, rows, col_widths=[4.0, 1.5, 1.5],
                               header_size=10, body_size=9,
                               header_alignments={0: L, 1: R, 2: R},
                               col_alignments={1: R, 2: R})
        else:
            # Patch AE: extended GL limit rows (Employee Benefits, Sexual Abuse /
            # A&M, Assault & Battery) with no extracted value must not render as
            # "Not found". If the quote carries a matching EXCLUSION form, show
            # "Excluded"; otherwise drop the row entirely (silent) — per Stefan:
            # a value we couldn't find is not client-facing information.
            if coverage_key.startswith("general_liability"):
                _empty_vals = {"", "not found", "n/a", "none", "not applicable", "unknown", "tbd"}
                _ext_topics = {
                    "employee benefits": ("employee benefit",),
                    "sexual abuse / a&m": ("sexual abuse", "abuse & molestation", "abuse and molestation",
                                           "abuse or molestation", "abuse/molestation", "molestation"),
                    "assault and battery": ("assault",),
                }
                _excl_text = " || ".join(
                    str(_f.get("description", "") if isinstance(_f, dict) else _f).lower()
                    for _f in ((cov.get("forms_endorsements") or []) +
                               (cov.get("additional_coverages") or []))
                )
                def _gl_limit_keep(_desc, _val):
                    _d = str(_desc or "").lower()
                    _v = str(_val or "").strip().lower()
                    for _topic_kws in _ext_topics.values():
                        if any(_kw in _d for _kw in _topic_kws):
                            if _v not in _empty_vals:
                                return (_desc, _val)  # real value extracted — keep
                            # No value: excluded on the quote -> say so; else drop
                            for _kw in _topic_kws:
                                if _kw in _excl_text and "exclusion" in _excl_text:
                                    # confirm the exclusion wording references this topic
                                    for _seg in _excl_text.split(" || "):
                                        if _kw in _seg and "exclusion" in _seg:
                                            return (_desc, "Excluded")
                            return None  # silent — not quoted, not excluded
                    return (_desc, _val)  # not an extended row — keep as-is
                _new_limits = []
                for lim in limits:
                    if isinstance(lim, dict):
                        _r = _gl_limit_keep(lim.get("description", "") or lim.get("type", ""),
                                            lim.get("limit", "") or lim.get("amount", ""))
                        if _r is None:
                            continue
                        lim = dict(lim)
                        lim["description"], lim["limit"] = _r
                    _new_limits.append(lim)
                limits = _new_limits
            add_subsection_header(doc, "Coverage Limits")
            headers = ["Description", "Limit"]
            rows = [[lim.get("description", "") or lim.get("type", ""), lim.get("limit", "") or lim.get("amount", "")] if isinstance(lim, dict) else [str(lim), ""] for lim in limits]
            L = WD_ALIGN_PARAGRAPH.LEFT
            C = WD_ALIGN_PARAGRAPH.CENTER
            R = WD_ALIGN_PARAGRAPH.RIGHT
            # Right-align numeric Limit values; center the "Limit" header.
            if coverage_key in ("umbrella", "cyber", "epli", "flood", "terrorism"):
                limit_body_align = {1: C}
            else:
                limit_body_align = {1: R}
            create_styled_table(doc, headers, rows, col_widths=[5.0, 2.0],
                               header_size=10, body_size=10,
                               header_alignments={0: L, 1: C},
                               col_alignments=limit_body_align)

    # Per-location property coverage breakdown
    if coverage_key == "property":
        cbl = cov.get("coverage_by_location", [])
        # Fallback: if the property quote didn't expose a per-location/per-building
        # breakdown, derive one from the SOV. AmRisc / hospitality SOVs typically
        # carry Real Property, Personal Property (Contents), Business Income,
        # plus Pool/Sign/Outdoor values per building — exactly what brokers want
        # shown on the Property Coverage page. We build a cbl-shaped list so the
        # existing renderer handles it.
        _need_sov_cbl = (not cbl) or (isinstance(cbl, list) and len(cbl) < 2)
        _sov_locs_for_cbl = sov_data.get("locations", []) if sov_data else []
        # Pull non-empty per-building rows
        _sov_rows = [l for l in _sov_locs_for_cbl if isinstance(l, dict) and (
            (l.get("building_value") or 0) > 0 or
            (l.get("contents_value") or 0) > 0 or
            (l.get("bi_value") or 0) > 0 or
            (l.get("other_value") or 0) > 0 or
            (l.get("sign_value") or 0) > 0 or
            (l.get("pool_value") or 0) > 0
        )]
        if _need_sov_cbl and len(_sov_rows) >= 1:
            _has_other = any(((l.get("other_value") or 0) + (l.get("sign_value") or 0) +
                              (l.get("pool_value") or 0)) > 0 for l in _sov_rows)
            cbl = []
            for i, l in enumerate(_sov_rows, 1):
                # SOV parser exposes "building_num" / "location_num" / "dba" — accept
                # the legacy alternates as fallbacks so we keep working if upstream
                # field names change in the future.
                _bldg_no = (l.get("building_num") or l.get("location_num") or
                            l.get("bldg_no") or l.get("building_no") or l.get("loc_no") or i)
                _loc_name = (l.get("dba") or l.get("location_name") or
                             l.get("name") or l.get("occupancy") or l.get("description") or "").strip()
                _addr = (l.get("address") or "").strip()
                if _loc_name:
                    _label = f"Bldg {_bldg_no}: {_loc_name}"
                elif _addr:
                    _label = f"Bldg {_bldg_no}: {_addr}"
                else:
                    _label = f"Building {_bldg_no}"
                _other_combined = ((l.get("other_value") or 0) + (l.get("sign_value") or 0)
                                   + (l.get("pool_value") or 0))
                cbl.append({
                    "address": _label,
                    "building_value": fmt_currency(l.get("building_value") or 0) if (l.get("building_value") or 0) else "—",
                    "bpp_value": fmt_currency(l.get("contents_value") or 0) if (l.get("contents_value") or 0) else "—",
                    "business_income": fmt_currency(l.get("bi_value") or 0) if (l.get("bi_value") or 0) else ("Included" if i > 1 else "—"),
                    "other_value": fmt_currency(_other_combined) if _other_combined else "—",
                    "tiv": fmt_currency(l.get("tiv") or 0) if (l.get("tiv") or 0) else "",
                    "_has_other": _has_other,
                })
            # Append a TOTAL row for clarity
            _tot_bv = sum((l.get("building_value") or 0) for l in _sov_rows)
            _tot_cv = sum((l.get("contents_value") or 0) for l in _sov_rows)
            _tot_bi = sum((l.get("bi_value") or 0) for l in _sov_rows)
            _tot_other = sum(((l.get("other_value") or 0) + (l.get("sign_value") or 0)
                              + (l.get("pool_value") or 0)) for l in _sov_rows)
            _tot_tiv = sum((l.get("tiv") or 0) for l in _sov_rows)
            cbl.append({
                "address": "Total",
                "building_value": fmt_currency(_tot_bv) if _tot_bv else "",
                "bpp_value": fmt_currency(_tot_cv) if _tot_cv else "",
                "business_income": fmt_currency(_tot_bi) if _tot_bi else "",
                "other_value": fmt_currency(_tot_other) if _tot_other else "",
                "tiv": fmt_currency(_tot_tiv) if _tot_tiv else "",
                "_has_other": _has_other,
                "_total_row": True,
            })
            logger.info(f"Property: derived coverage_by_location from SOV ({len(cbl)-1} buildings + total)")

        if cbl and isinstance(cbl, list) and len(cbl) > 1 and not sov_rendered:
            add_subsection_header(doc, "Coverage by Location")
            # If any building has Other (signs/pools/outdoor), include that column.
            _has_other_col = any(isinstance(l, dict) and l.get("_has_other") for l in cbl)
            if _has_other_col:
                cbl_headers = ["Location", "Building", "Contents", "Business Income", "Other", "TIV"]
                _col_widths = [2.4, 1.1, 1.1, 1.2, 0.9, 1.0]
            else:
                cbl_headers = ["Location", "Building", "BPP", "Business Income"]
                _col_widths = [3.0, 1.5, 1.5, 1.5]
            cbl_rows = []
            for loc in cbl:
                if isinstance(loc, dict):
                    addr = loc.get("address", "")
                    if len(addr) > 45:
                        addr = addr[:42] + "..."
                    prem = loc.get("premise", "")
                    # Only prefix with a short premises number — never a carrier LID
                    # (HotelBound "Prem 37745781502:" bled through here before).
                    _prem_ok = False
                    try:
                        _prem_ok = 0 < int(str(prem).strip()) < 1000
                    except (TypeError, ValueError):
                        _prem_ok = bool(prem) and len(str(prem)) <= 4
                    label = f"Loc {prem}: {addr}" if _prem_ok else addr
                    row = [
                        label,
                        loc.get("building_value", ""),
                        loc.get("bpp_value", ""),
                        loc.get("business_income", ""),
                    ]
                    if _has_other_col:
                        row.append(loc.get("other_value", ""))
                        row.append(loc.get("tiv", ""))
                    cbl_rows.append(row)
            if cbl_rows:
                _C = WD_ALIGN_PARAGRAPH.CENTER
                _val_cols = {i: _C for i in range(1, len(cbl_headers))}
                create_styled_table(doc, cbl_headers, cbl_rows,
                                   col_widths=_col_widths,
                                   header_size=9, body_size=9,
                                   header_alignments={0: WD_ALIGN_PARAGRAPH.LEFT, **_val_cols},
                                   col_alignments=_val_cols)

    # Deductibles (Property)
    deductibles = cov.get("deductibles", [])
    # Filter out deductibles for perils that are NOT COVERED in additional_coverages/sublimits
    if deductibles and coverage_key == "property" and not cov.get("program_template"):
        _addl_covs = cov.get("additional_coverages", [])
        _not_covered_perils = set()
        for ac in _addl_covs:
            if isinstance(ac, dict):
                _ac_limit = (str(ac.get("limit", "")) or "").upper()
                if "NOT COVERED" in _ac_limit or _ac_limit == "EXCLUDED":
                    _ac_desc = (ac.get("description", "") or "").lower()
                    _not_covered_perils.add(_ac_desc)
        if _not_covered_perils:
            _filtered = []
            for ded in deductibles:
                if isinstance(ded, dict):
                    _ded_desc = (ded.get("description", "") or ded.get("type", "") or "").lower()
                    # Check if this deductible's peril matches any NOT COVERED sublimit
                    _is_excluded = False
                    for ncp in _not_covered_perils:
                        # Match "named storm" ded to "named windstorm" sublimit, etc.
                        if (ncp in _ded_desc or _ded_desc in ncp or
                            ("named" in ncp and "wind" in ncp and "named" in _ded_desc and "storm" in _ded_desc) or
                            ("named" in _ded_desc and "storm" in _ded_desc and "named" in ncp and "wind" in ncp)):
                            _is_excluded = True
                            break
                    if not _is_excluded:
                        _filtered.append(ded)
                else:
                    _filtered.append(ded)
            deductibles = _filtered
    if deductibles and _hb and _hb.get("detected"):
        _render_hotelbound_deductibles(doc, cov, deductibles)
    elif deductibles:
        add_subsection_header(doc, "Deductibles")
        headers = ["Peril", "Deductible"]
        rows = [[ded.get("description", "") or ded.get("type", ""), ded.get("amount", "")] if isinstance(ded, dict) else [str(ded), ""] for ded in deductibles]
        L = WD_ALIGN_PARAGRAPH.LEFT
        create_styled_table(doc, headers, rows, col_widths=[4.5, 3.0],
                           header_size=10, body_size=10,
                           header_alignments={0: L, 1: L})
    
    # Coinsurance & Valuation (Property)
    coinsurance = cov.get("coinsurance", [])
    valuation = cov.get("valuation", "")
    if coinsurance or valuation:
        add_subsection_header(doc, "Coinsurance & Valuation")
        headers = ["Coverage", "Coinsurance / Limitation"]
        # Patch AB: when the quote carries an Agreed Amount Endorsement, the
        # coinsurance percentage is superseded — show "Agreed Amount (via
        # endorsement)" instead of a bare percentage.
        _has_agreed_amount = False
        for _aa_src in (cov.get("forms_endorsements", []) or [],
                        cov.get("policy_attachments", []) or []):
            for _aa_f in _aa_src:
                _aa_txt = (_aa_f.get("description", "") if isinstance(_aa_f, dict) else str(_aa_f)) or ""
                if "agreed amount" in _aa_txt.lower():
                    _has_agreed_amount = True
                    break
            if _has_agreed_amount:
                break
        import re as _re_coin
        rows = []
        for ci in coinsurance:
            if isinstance(ci, dict):
                cov_name = ci.get("coverage", "")
                pct = ci.get("percentage", "")
                limitation = ci.get("limitation", "")
                val = limitation if limitation else pct
                # Patch AC: the quote's own coinsurance line may carry the waiver
                # text directly ("100% (Waived by Agreed Amount Endorsement)") —
                # treat that as the trigger even when the endorsement didn't make
                # the extracted forms list.
                if val and ("agreed amount" in str(val).lower()
                            or (_has_agreed_amount
                                and _re_coin.match(r'^\s*\d{1,3}\s*%\s*$', str(val)))):
                    val = "Agreed Amount (via endorsement)"
                if val:
                    rows.append([cov_name, val])
        if valuation:
            rows.append(["Valuation", valuation])
        if rows:
            L = WD_ALIGN_PARAGRAPH.LEFT
            create_styled_table(doc, headers, rows, col_widths=[4.5, 3.0],
                               header_size=10, body_size=10,
                               header_alignments={0: L, 1: L})

    # Minimum Earned Premium & Fully Earned Fees (HotelBound)
    if _hb and _hb.get("detected") and cov.get("earned_premium_disclosure"):
        _render_hotelbound_earned_premium(doc, cov, _hb)

    # Terrorism Liability Extension (terrorism_liability.py, Oct 20 2026): the liability part of a
    # standalone terrorism policy (AEGIS Terror Shield "General Liability Extension (Act of
    # Terrorism, Act of Sabotage) (Claims Made and Reported)" - $2M each claim / aggregate,
    # claims made and reported, retroactive date, defense within limits). Vista Lodging missed it.
    _tle = cov.get("liability_extension") if str(coverage_key).startswith("terrorism") else None
    if isinstance(_tle, dict) and (_tle.get("limit_each") or str(_tle.get("limit") or "").strip()):
        try:
            from terrorism_liability import describe_terms
            _si = ""
            for _lim in (cov.get("limits") or []):
                if not isinstance(_lim, dict):
                    continue
                _ld = str(_lim.get("description") or "").lower()
                if "liability" in _ld:
                    continue
                _lv = str(_lim.get("limit") or "")
                _m_si = re.search(r"\$\s?\d{1,3}(?:,\d{3})+", _lv)
                if _m_si and ("occurrence" in _ld or "sum insured" in _ld or "terrorism" in _ld or "policy limit" in _ld):
                    _si = _m_si.group(0)
                    break
            _tle_rows = describe_terms(_tle, _si)
        except Exception as _tle_err:
            logger.warning(f"Terrorism liability extension rows failed (non-fatal): {_tle_err}")
            _tle_rows = [[str(k).replace("_", " ").title(), str(v)] for k, v in _tle.items()
                         if isinstance(v, str) and v.strip()]
        if _tle_rows:
            add_subsection_header(doc, "Terrorism Liability Extension")
            _Lx = WD_ALIGN_PARAGRAPH.LEFT
            create_styled_table(doc, ["Item", "Details"], _tle_rows, col_widths=[2.0, 5.5],
                                header_size=10, body_size=9, header_alignments={0: _Lx, 1: _Lx})

    # Layer Description (Excess Property)
    layer_desc = cov.get("layer_description", "")
    if layer_desc and coverage_key in ("excess_property", "excess_property_2"):
        add_formatted_paragraph(doc, f"Layer: {layer_desc}", size=11, bold=True, space_after=6)
    
    # Schedule of Hazards (GL)
    hazards = cov.get("schedule_of_hazards", [])
    if hazards:
        add_subsection_header(doc, "Schedule of Hazards")
        headers = ["Location", "Classification", "Code", "Basis", "Exposure"]
        rows = [[
            h.get("location", ""),
            h.get("classification", ""),
            h.get("code", ""),
            h.get("basis", ""),
            h.get("exposure", "")
        ] if isinstance(h, dict) else [str(h), "", "", "", ""] for h in hazards]
        create_styled_table(doc, headers, rows,
                          col_widths=[1.5, 2.5, 0.8, 1.0, 1.2],
                          header_size=9, body_size=9)
    
    # Schedule of Classes (GL - location exposures)
    classes = cov.get("schedule_of_classes", [])
    if classes:
        add_subsection_header(doc, "Exposures")
        from docx.enum.text import WD_ALIGN_PARAGRAPH as WD_ALIGN
        # Check if we have address/brand data for the enhanced format
        has_address = any(c.get("address") or c.get("brand_dba") for c in classes if isinstance(c, dict))
        # Check if we have class codes and rates (class-code-based format like AmTrust)
        has_class_code = any(c.get("class_code") for c in classes if isinstance(c, dict))
        has_rate = any(c.get("rate") for c in classes if isinstance(c, dict))
        
        if has_address:
            # Enhanced format with address/brand: Address | Brand/DBA | Code | Classification | Rate | Exposure
            if has_class_code or has_rate:
                headers = ["Address", "Brand / DBA", "Code", "Classification", "Rate", "Exposure"]
                rows = []
                for c in classes:
                    if not isinstance(c, dict):
                        continue
                    addr = c.get("address", "")
                    brand = c.get("brand_dba", "")
                    if not addr and c.get("location"):
                        addr = c.get("location", "")
                    classification = c.get("classification", "")
                    class_code = c.get("class_code", "")
                    rate = c.get("rate", "")
                    exposure_basis = c.get("exposure_basis", "")
                    exposure = c.get("exposure", "")
                    # Format exposure with basis
                    if exposure_basis and exposure:
                        exposure_str = f"{exposure} ({exposure_basis})"
                    else:
                        exposure_str = str(exposure) if exposure else ""
                    rows.append([addr, brand, str(class_code), classification, str(rate), exposure_str])
                create_styled_table(doc, headers, rows,
                                  col_widths=[1.8, 1.2, 0.6, 1.5, 0.6, 1.3],
                                  header_size=8, body_size=7,
                                  col_alignments={4: WD_ALIGN.RIGHT, 5: WD_ALIGN.RIGHT})
            else:
                # Address-based without class codes: Address | Brand/DBA | Classification | Exposure | Premium
                headers = ["Address", "Brand / DBA", "Classification", "Exposure", "Premium"]
                rows = []
                for c in classes:
                    if not isinstance(c, dict):
                        continue
                    addr = c.get("address", "")
                    brand = c.get("brand_dba", "")
                    if not addr and c.get("location"):
                        addr = c.get("location", "")
                    classification = c.get("classification", "")
                    exposure_basis = c.get("exposure_basis", "")
                    exposure = c.get("exposure", "")
                    premium = c.get("premium", "")
                    if exposure_basis and exposure:
                        exposure_str = f"{exposure} ({exposure_basis})"
                    else:
                        exposure_str = str(exposure) if exposure else ""
                    rows.append([addr, brand, classification, exposure_str, str(premium) if premium else ""])
                create_styled_table(doc, headers, rows,
                                  col_widths=[2.0, 1.5, 1.5, 1.3, 1.0],
                                  header_size=8, body_size=8,
                                  col_alignments={3: WD_ALIGN.RIGHT, 4: WD_ALIGN.RIGHT})
        else:
            # Class-code-based format (no addresses): Code | Classification | Rate | Exposure | Basis
            headers = ["Code", "Classification", "Rate", "Exposure", "Exposure Basis"]
            rows = []
            for c in classes:
                if not isinstance(c, dict):
                    continue
                class_code = c.get("class_code", c.get("location", ""))
                classification = c.get("classification", "")
                rate = c.get("rate", "")
                exposure = c.get("exposure", "")
                exposure_basis = c.get("exposure_basis", "")
                rows.append([str(class_code), classification, str(rate), str(exposure), exposure_basis])
            create_styled_table(doc, headers, rows,
                              col_widths=[0.8, 2.5, 0.8, 1.5, 1.4],
                              header_size=9, body_size=8,
                              col_alignments={2: WD_ALIGN.RIGHT, 3: WD_ALIGN.RIGHT})
    
    # Rating Basis (WC)
    rating = cov.get("rating_basis", [])
    if isinstance(rating, (str, dict)):
        rating = [rating]          # a single row or a one-line basis ("Sales") — never crash on it
    if isinstance(rating, list) and rating:
        add_subsection_header(doc, "Rating Basis")
        rows = []
        for r in rating:
            if isinstance(r, dict):
                rows.append([str(r.get("state", "") or ""), str(r.get("location", "") or ""), str(r.get("class_code", "") or ""),
                             str(r.get("classification", "") or r.get("description", "") or ""),
                             str(r.get("payroll", "") or r.get("exposure", "") or ""), str(r.get("rate", "") or ""),
                             str(r.get("premium", "") or "")])
            elif r not in (None, ""):
                rows.append(["", "", "", str(r), "", "", ""])
        if rows:
            # Columns with nothing in them are left out (Markel prints no location; most
            # quotes print a premium per class row) - Oct 20 2026.
            _rb_cols = [("State", 0.6), ("Location", 1.4), ("Class Code", 0.8), ("Classification", 2.2),
                        ("Payroll", 1.1), ("Rate", 0.7), ("Premium", 0.9)]
            _keep = [i for i, _c in enumerate(_rb_cols) if i in (0, 2, 3) or any(str(r[i]).strip() for r in rows)]
            _w = [_rb_cols[i][1] for i in _keep]
            _scale = 7.5 / sum(_w) if sum(_w) else 1
            _R = WD_ALIGN_PARAGRAPH.RIGHT
            _hdr = [_rb_cols[i][0] for i in _keep]
            # The column is payroll on a workers comp quote only. A liability or excess quote
            # rates on sales, rooms or another base (Kinsale excess, Nov 30 2026: "per $1,000
            # Gross Sales" printed under "Payroll").
            _rb_payroll = (str(coverage_key or "").lower().startswith("workers")
                           or any(isinstance(r, dict) and str(r.get("payroll", "") or "").strip() for r in rating))
            if not _rb_payroll:
                _hdr = ["Exposure" if h == "Payroll" else h for h in _hdr]
            _al = {j: _R for j, i in enumerate(_keep) if _rb_cols[i][0] in ("Payroll", "Rate", "Premium")}
            create_styled_table(doc, _hdr, [[r[i] for i in _keep] for r in rows],
                              col_widths=[x * _scale for x in _w],
                              header_size=9, body_size=9, col_alignments=_al)

    # Premium Development (WC rating worksheet: manual premium -> final premium; Oct 20 2026)
    _pdev = cov.get("premium_development") or []
    if isinstance(_pdev, (str, dict)):
        _pdev = [_pdev]
    _pdev_rows = []
    for _pr in (_pdev if isinstance(_pdev, list) else []):
        if isinstance(_pr, dict):
            _it = str(_pr.get("item") or _pr.get("description") or _pr.get("label") or "").strip()
            if _it:
                _pdev_rows.append([_it, str(_pr.get("factor") or "").strip(), str(_pr.get("amount") or "").strip()])
        elif isinstance(_pr, str) and _pr.strip():
            _pdev_rows.append([_pr.strip(), "", ""])
    if _pdev_rows:
        add_subsection_header(doc, "Premium Development")
        _Lp, _Cp, _Rp = WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT
        _pdev_tbl = create_styled_table(doc, ["Rating Step", "Factor", "Amount"], _pdev_rows,
                                        col_widths=[4.6, 1.6, 1.3], header_size=9, body_size=9,
                                        header_alignments={0: _Lp, 1: _Cp, 2: _Rp},
                                        col_alignments={1: _Cp, 2: _Rp})
        if _pdev_rows[-1][0].lower().startswith(("final", "total", "estimated annual")):
            for _cell in _pdev_tbl.rows[-1].cells:
                for _pp in _cell.paragraphs:
                    for _rr in _pp.runs:
                        _rr.font.bold = True
    
    # Vehicle Schedule (Auto)
    vehicles = cov.get("vehicle_schedule", [])
    if vehicles:
        add_subsection_header(doc, "Vehicle Schedule")
        headers = ["Year", "Make", "Model", "VIN", "Garage Location"]
        rows = []
        for v in vehicles:
            if isinstance(v, dict):
                rows.append([v.get("year", ""), v.get("make", ""), v.get("model", ""),
                             v.get("vin", ""), v.get("garage_location", "")])
            else:
                rows.append(["", "", str(v), "", ""])
        # the last column is left out when no vehicle carries a garage location
        if not any(str(r[4] or "").strip() for r in rows):
            headers, rows = headers[:4], [r[:4] for r in rows]
            create_styled_table(doc, headers, rows, col_widths=[0.8, 1.8, 2.0, 2.9],
                              header_size=9, body_size=9)
        else:
            create_styled_table(doc, headers, rows,
                              col_widths=[0.6, 1.2, 1.2, 2.5, 2.0],
                              header_size=9, body_size=9)

    # Rated Drivers (Auto) - Dec 15 2026, Murphco / Progressive: the quote's 19 rated drivers
    # never reached the proposal. Name and points only; a date of birth is never printed.
    drivers = cov.get("drivers", [])
    if isinstance(drivers, list) and drivers:
        d_rows = []
        for d in drivers:
            if isinstance(d, dict):
                _dn = str(d.get("name", "") or "").strip()
                if _dn:
                    _pts = d.get("points", "")
                    d_rows.append([_dn, "" if _pts in (None, "") else str(_pts)])
            elif str(d or "").strip():
                d_rows.append([str(d).strip(), ""])
        if d_rows:
            add_subsection_header(doc, "Rated Drivers")
            _has_pts = any(r[1] for r in d_rows)
            d_rows = [[str(i), r[0]] + ([r[1]] if _has_pts else []) for i, r in enumerate(d_rows, 1)]
            _Cd = WD_ALIGN_PARAGRAPH.CENTER
            create_styled_table(doc, ["#", "Driver"] + (["Points"] if _has_pts else []), d_rows,
                              col_widths=[0.5, 5.8, 1.2] if _has_pts else [0.5, 7.0],
                              header_size=9, body_size=9,
                              col_alignments={0: _Cd, 2: _Cd} if _has_pts else {0: _Cd})
            _dp = doc.add_paragraph()
            _dr = _dp.add_run("Only the drivers listed above are rated on this quote. Please confirm the list is complete "
                              "and tell us of any driver to add or remove before binding.")
            _dr.italic = True
            _dr.font.size = Pt(8)
    
    # Additional Coverages
    addl = cov.get("additional_coverages", [])
    if addl:
        # Use "Sublimits of Liability / Extensions" for property, "Additional Coverages" for others
        addl_title = "Sublimits of Liability / Extensions" if coverage_key == "property" else "Additional Coverages"
        add_subsection_header(doc, addl_title)
        has_ded = any(ac.get("deductible") for ac in addl if isinstance(ac, dict))
        L = WD_ALIGN_PARAGRAPH.LEFT
        if has_ded:
            headers = ["Description", "Limit", "Deductible"]
            rows = [[ac.get("description", "") or ac.get("coverage", "") or ac.get("name", ""), ac.get("limit", ""), ac.get("deductible", "")] if isinstance(ac, dict) else [str(ac), "", ""] for ac in addl]
            _addl_table = create_styled_table(doc, headers, rows, col_widths=[3.5, 2.0, 2.0],
                              header_alignments={0: L, 1: L, 2: L})
        else:
            headers = ["Description", "Limit"]
            rows = [[ac.get("description", "") or ac.get("coverage", "") or ac.get("name", ""), ac.get("limit", "")] if isinstance(ac, dict) else [str(ac), ""] for ac in addl]
            _addl_table = create_styled_table(doc, headers, rows, col_widths=[4.5, 3.0],
                              header_alignments={0: L, 1: L})
        # Highlight high-risk exclusions (trafficking, abuse/molestation, assault & battery).
        # A property sublimits schedule is a list of coverage extensions, not
        # exclusions, so it is never flagged (Stefan, Oct 6 2026).
        if addl_title != "Sublimits of Liability / Extensions":
            _apply_high_risk_highlight(_addl_table, coverage_key=coverage_key)
    elif coverage_key == "property":
        # No Additional Coverages / Sublimits extracted - render Review Required placeholder so broker verifies against quote
        add_subsection_header(doc, "Sublimits of Liability / Extensions")
        add_formatted_paragraph(doc,
            "Review Required - Additional Coverages / Sublimits were not located in the carrier quote. "
            "Broker and account executive must verify Business Income, Ordinance or Law, Equipment Breakdown, "
            "Spoilage, Debris Removal, Pollutant Cleanup, Valuable Papers, Accounts Receivable, and Water Backup "
            "limits directly against the carrier-issued policy prior to binding.",
            size=9, italic=True, color=CHARCOAL, space_after=6)
    
    # Underlying Insurance (Umbrella)
    underlying = cov.get("underlying_insurance", [])
    if underlying:
        add_subsection_header(doc, "Underlying Insurance")
        headers = ["Carrier", "Coverage", "Limits"]
        # GPT sometimes returns underlying_insurance as a list of strings.
        # Guard with isinstance: dict rows render normally; string rows go
        # into the first column verbatim so the data is at least visible.
        rows = []
        for u in underlying:
            if isinstance(u, dict):
                rows.append([u.get("carrier", ""), u.get("coverage", ""), u.get("limits", "")])
            else:
                rows.append([str(u), "", ""])
        if carrier_names.active():
            # Coverage and Limits only; a row the model returned as one string keeps its text
            # (scrub_document takes any name out of it)
            create_styled_table(doc, headers[1:], [[r[1] or r[0], r[2]] for r in rows], col_widths=[3.0, 4.5],
                                col_alignments={1: WD_ALIGN_PARAGRAPH.CENTER})
        else:
            create_styled_table(doc, headers, rows, col_widths=[2.5, 2.5, 2.5],
                              col_alignments={2: WD_ALIGN_PARAGRAPH.CENTER})

    # StarStone umbrella (Great Point): the minimum underlying limits the insured has to carry,
    # as the quote prints them (starstone_umbrella.py; Stefan, Dec 22 2026)
    try:
        from starstone_umbrella import minimum_requirements_for, REQUIREMENTS_TITLE
        _mur = minimum_requirements_for(coverage_key, cov)
    except Exception as _mur_err:
        logger.warning(f"Minimum underlying requirements skipped for {coverage_key}: {_mur_err}")
        _mur = None
    if _mur:
        _mur_rows = []
        for _mr in _mur.get("rows") or []:
            if not isinstance(_mr, dict):
                continue
            _ml = _mr.get("limits")
            _ml = [str(x).strip() for x in (_ml if isinstance(_ml, list) else [_ml]) if str(x or "").strip()]
            if str(_mr.get("coverage") or "").strip() and _ml:
                _mur_rows.append([str(_mr["coverage"]).strip(), "\n".join(_ml)])
        if _mur_rows:
            add_subsection_header(doc, REQUIREMENTS_TITLE)
            _mur_L = WD_ALIGN_PARAGRAPH.LEFT
            create_styled_table(doc, ["Coverage", "Minimum Retained Limit"], _mur_rows,
                                col_widths=[2.9, 4.6], header_size=9, body_size=9,
                                header_alignments={0: _mur_L, 1: _mur_L})
            if str(_mur.get("footnote") or "").strip():
                add_formatted_paragraph(doc, str(_mur["footnote"]).strip(), size=8, italic=True,
                                        color=CHARCOAL, space_before=4, space_after=6)

    # Excess Liquor Liability: the hotels the quote limits it to (WG Hotel, Nov 24 2026: General
    # Star wrote it for the two hotels that serve alcohol, not for all seven)
    if coverage_key == "excess_liquor_liability":
        _xl_rows, _xl_seen = [], set()
        _xl_dp = cov.get("designated_premises")
        for _xa in _xl_dp if isinstance(_xl_dp, list) else ([_xl_dp] if isinstance(_xl_dp, str) else []):
            _xa = (_xa.get("address") if isinstance(_xa, dict) else _xa) or ""
            _xk = _normalize_addr(_xa) if isinstance(_xa, str) else ""
            if _xk and re.search(r"\d", _xk) and _xk not in _xl_seen:
                _xl_seen.add(_xk)
                _xl_rows.append([str(len(_xl_rows) + 1), _xa.strip()])
        if _xl_rows:
            add_subsection_header(doc, "Covered Locations")
            add_formatted_paragraph(doc,
                "This Excess Liquor Liability policy applies only to the following locations, "
                "as identified on the carrier quote:",
                size=9, italic=True, color=CHARCOAL)
            _xl_L = WD_ALIGN_PARAGRAPH.LEFT
            create_styled_table(doc, ["#", "Address"], _xl_rows, col_widths=[0.4, 7.1],
                                header_size=9, body_size=8, header_alignments={0: _xl_L, 1: _xl_L})

    # Tower Structure (Umbrella). Never under Excess Liquor Liability: it is not a layer of the tower.
    tower = cov.get("tower_structure", [])
    if tower and coverage_key != "excess_liquor_liability":
        add_subsection_header(doc, "Umbrella Tower Structure")
        headers = ["Layer", "Carrier", "Limits"]
        # Same isinstance guard as underlying_insurance — GPT occasionally
        # returns tower_structure rows as strings.
        rows = []
        for t in tower:
            if isinstance(t, dict):
                rows.append([
                    t.get("layer", ""),
                    t.get("carrier", ""),
                    t.get("limits", ""),
                ])
            else:
                rows.append([str(t), "", ""])
        if carrier_names.active():
            create_styled_table(doc, ["Layer", "Limits"], [[r[0], r[2]] for r in rows],
                                col_widths=[2.5, 4.5], header_size=9, body_size=9)
        else:
            create_styled_table(doc, headers, rows,
                              col_widths=[1.0, 3.2, 2.8],
                              header_size=9, body_size=9)
    
    # ── Terms & Conditions (program templates) ────────────────────────────
    _tc_src = cov.get("terms_conditions") or []
    if isinstance(_tc_src, list) and _tc_src:
        try:
            from subjectivity_rules import clean_items as _clean_tc
            _tc_src, _tc_rm, _tc_ch = _clean_tc(coverage_key, cov, list(_tc_src), rewrite=False, general=False)
        except Exception as _tc_err:
            logger.warning(f"Terms clean-up failed for {coverage_key} (non-fatal): {_tc_err}")
    _terms = [str(t if not isinstance(t, dict) else (t.get("description") or t.get("text") or "")).strip()
              for t in (_tc_src if isinstance(_tc_src, list) else [_tc_src])]
    _terms = [t for t in _terms if t]
    if _terms:
        add_subsection_header(doc, "Terms & Conditions")
        create_styled_table(doc, ["#", "Condition"], [[str(i), t] for i, t in enumerate(_terms, 1)],
                            col_widths=[0.5, 7.0], header_size=9, body_size=9)

    # ── Warrants (property-specific) ──────────────────────────────────────
    if _is_property_policy_key(coverage_key):
        _warrants = cov.get("warrants", []) or []
        if _warrants:
            add_subsection_header(doc, "Warrants")
            _w_headers = ["Warrant", "Consequence of Non-Compliance"]
            _w_rows = []
            for w in _warrants:
                if isinstance(w, dict):
                    _w_rows.append([w.get("condition", ""), w.get("consequence", "")])
                elif isinstance(w, str):
                    _w_rows.append([w, ""])
            if _w_rows:
                create_styled_table(doc, _w_headers, _w_rows,
                                    col_widths=[3.0, 4.5],
                                    header_size=9, body_size=9)

    # ── Policy Attachments (property-specific) ────────────────────────────
    if _is_property_policy_key(coverage_key):
        _attachments = cov.get("policy_attachments", []) or []
        # Patch AB: drop attachments that duplicate the Forms & Endorsements
        # schedule. Starr quotes list every endorsement BOTH as a numbered
        # attachment (1-68) and in the forms schedule — duplicated wording
        # adds length and confusion. Keep only genuinely non-form notes
        # (e.g. "Boiler & Machinery is included").
        if _attachments:
            import re as _re_att
            def _att_norm(_s):
                return _re_att.sub(r'\s+', ' ', _re_att.sub(r'[^a-z0-9 ]', ' ', str(_s).lower())).strip()
            _form_descs = set()
            for _f in (cov.get("forms_endorsements", []) or []):
                if isinstance(_f, dict):
                    _fd = _att_norm(_f.get("description", ""))
                    if _fd:
                        _form_descs.add(_fd)
            def _dup_of_form(_att):
                _a = _att_norm(_att)
                if not _a:
                    return True
                if _a in _form_descs:
                    return True
                for _d in _form_descs:
                    if len(_a) >= 8 and len(_d) >= 8 and (_a in _d or _d in _a):
                        return True
                return False
            _kept_atts = [att for att in _attachments
                          if not _dup_of_form(att.get("description", "") if isinstance(att, dict) else att)]
            if len(_kept_atts) != len(_attachments):
                logger.info(f"Policy Attachments ({coverage_key}): dropped "
                            f"{len(_attachments) - len(_kept_atts)} of {len(_attachments)} "
                            f"rows duplicated in Forms & Endorsements")
            _attachments = _kept_atts
        if _attachments:
            add_subsection_header(doc, "Policy Attachments")
            _a_headers = ["#", "Attachment"]
            def _att_text(att):
                if isinstance(att, dict):
                    return str(att.get("description") or att.get("name") or att.get("title") or "").strip()
                return str(att or "").strip()
            _att_texts = [_att_text(att) for att in _attachments]
            _a_rows = [[str(idx + 1), txt] for idx, txt in enumerate(t for t in _att_texts if t)]
            if _a_rows:
                create_styled_table(doc, _a_headers, _a_rows,
                                    col_widths=[0.5, 7.0],
                                    header_size=9, body_size=9)

    # Forms & Endorsements
    forms = cov.get("forms_endorsements", [])
    # Strip forms whose prefixes belong to a sibling coverage in the same
    # submission. Table-driven via COVERAGE_FORM_REJECT_PREFIXES so every
    # coverage gets the same safety-net treatment. Plain-text entries with
    # no form_number are always kept (umbrella exclusion list pattern).
    forms, _dropped = _filter_cross_contaminated_forms(forms, coverage_key)
    if _dropped:
        logger.info(f"Forms filter: dropped {_dropped} cross-contaminated rows from {coverage_key}")
    # Critical coverages MUST show forms — add placeholder if empty
    _critical_form_coverages = {"property", "general_liability", "crime", "umbrella", "umbrella_layer_2",
                                 "umbrella_layer_3", "umbrella_layer_4", "workers_comp",
                                 "workers_compensation", "commercial_auto"}
    if forms:
        add_subsection_header(doc, "Forms & Endorsements")
        headers = ["Form Number", "Description"]
        rows = [[f.get("form_number", ""), f.get("description", "")] if isinstance(f, dict) else ["", str(f)] for f in forms]
        L = WD_ALIGN_PARAGRAPH.LEFT
        _forms_table = create_styled_table(doc, headers, rows, col_widths=[2.0, 5.5],
                           header_size=9, body_size=9,
                           header_alignments={0: L, 1: L})
        # Flag high-risk exclusions (trafficking, abuse/molestation, assault & battery)
        # with yellow highlight + bold red text so they stand out for the broker/client
        _apply_high_risk_highlight(_forms_table, coverage_key=coverage_key)
        # Call out the flagged rows in words so the client cannot miss them, and
        # surface any schedule rows the audit could not place.
        try:
            _flagged = []
            for _f in forms:
                _fd = _f.get("description", "") if isinstance(_f, dict) else str(_f)
                _fn = _f.get("form_number", "") if isinstance(_f, dict) else ""
                if _is_high_risk_exclusion(f"{_fn} {_fd}", coverage_key) and _is_exclusion_form(_f if isinstance(_f, dict) else {"description": _fd}):
                    _flagged.append(" ".join(str(_fd).split()))
            if _flagged:
                _is_excess = str(coverage_key or "").lower().startswith(("umbrella", "excess"))
                _note = ("Key exclusions and limitations (highlighted above): " + "; ".join(_flagged) + ". "
                         "These forms remove or restrict coverage for exposures common to hotel operations. ")
                if _is_excess:
                    _note += ("Where the excess policy excludes coverage that is sublimited in the underlying policy, "
                              "the excess limit does not respond above that sublimit. ")
                _note += "Please review with your HUB service team before binding."
                add_formatted_paragraph(doc, _note, size=8.5, italic=True, color=CHARCOAL, space_after=6)
            _audit = cov.get("forms_audit") if isinstance(cov, dict) else None
            if isinstance(_audit, dict) and _audit.get("vetoed"):
                add_formatted_paragraph(doc,
                    "Review Required - the carrier quote's forms schedule lists additional forms that could not be "
                    "placed in this section automatically: " +
                    "; ".join(f"{v.get('form_number', '')} {v.get('description', '')}".strip() for v in _audit["vetoed"]) +
                    ". Verify the complete schedule against the carrier-issued policy.",
                    size=8.5, italic=True, color=CHARCOAL, space_after=6)
        except Exception as _note_err:
            logger.warning(f"Forms note failed (non-fatal): {_note_err}")
    elif coverage_key in _critical_form_coverages and str(coverage_key).startswith("workers_comp"):
        # A WC quote rarely prints a forms schedule; the policy is written on the carrier's filed
        # workers compensation and employers liability forms for the rating state(s).
        try:
            from workers_comp_quote import _STATES as _WC_STATE_NAMES
        except Exception:
            _WC_STATE_NAMES = {}
        _wc_states = ", ".join(_WC_STATE_NAMES.get(str(x).upper(), str(x))
                               for x in (cov.get("rating_states") or []) if x)
        add_subsection_header(doc, "Forms & Endorsements")
        add_formatted_paragraph(doc,
            "The carrier quote does not include a forms schedule. Coverage is written on the carrier's filed "
            "workers compensation and employers liability policy forms"
            + (f" for {_wc_states}" if _wc_states else "")
            + "; the forms and state endorsements will be confirmed on the issued policy.",
            size=9, italic=True, color=CHARCOAL, space_after=6)
    elif coverage_key in _critical_form_coverages:
        add_subsection_header(doc, "Forms & Endorsements")
        add_formatted_paragraph(doc,
            "Review Required - Form Schedule page not located in the carrier quote. "
            "Do not bind until the complete Forms & Endorsements schedule has been verified against the carrier-issued policy.",
            size=9, italic=True, color=CHARCOAL, space_after=6)
    
    # Additional Named Insureds (per-coverage)
    # Pull from the coverage data and cross-reference with SOV for hotel matching
    ani_list = cov.get("additional_named_insureds", []) or []
    # Also check additional_insureds (some extractors use this key)
    if not ani_list:
        ani_list = cov.get("additional_insureds", []) or []
    ani_list = [a for a in ani_list if not _is_sponsor_name(a, data)]
    if ani_list:
        add_subsection_header(doc, "Additional Named Insureds")
        # Cross-reference with SOV data to match insureds to hotels
        sov_locs = (data.get("sov_data") or {}).get("locations", []) if data.get("sov_data") else []
        headers_ani = ["#", "Additional Named Insured", "Location / Hotel"]
        rows_ani = []
        for idx_ani, ani in enumerate(ani_list, 1):
            if isinstance(ani, dict):
                ani_name = ani.get("name", "") or ani.get("insured", "") or ""
                ani_loc = ani.get("location", "") or ani.get("hotel", "") or ani.get("address", "") or ""
            else:
                ani_name = str(ani)
                ani_loc = ""
            # Try to match to SOV location if no location specified
            if not ani_loc and sov_locs:
                ani_name_lower = ani_name.lower()
                for sov_loc in sov_locs:
                    dba = (sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "") or "").lower()
                    corp = (sov_loc.get("corporate_name", "") or "").lower()
                    if dba and dba in ani_name_lower:
                        ani_loc = f"{sov_loc.get('address', '')}, {sov_loc.get('city', '')}, {sov_loc.get('state', '')}"
                        break
                    elif corp and corp in ani_name_lower:
                        ani_loc = f"{sov_loc.get('address', '')}, {sov_loc.get('city', '')}, {sov_loc.get('state', '')}"
                        break
            rows_ani.append([str(idx_ani), ani_name, ani_loc])
        L = WD_ALIGN_PARAGRAPH.LEFT
        create_styled_table(doc, headers_ani, rows_ani, col_widths=[0.4, 3.5, 3.6],
                           header_size=9, body_size=8,
                           header_alignments={0: L, 1: L, 2: L})

    # Schedule of Locations reference (GL variants and Crime — critical E&O requirement)
    if coverage_key in ("general_liability", "general_liability_alt_1", "general_liability_alt_2", "crime"):
        # Count locations from GL schedule_of_classes or designated_premises
        _loc_count = 0
        if coverage_key in ("general_liability", "general_liability_alt_1", "general_liability_alt_2"):
            _gl_classes = cov.get("schedule_of_classes", []) or []
            _gl_premises = cov.get("designated_premises", []) or []
            _skip_classes = {"hired auto", "non-owned auto", "loss control", "package store",
                            "category vi", "sundry", "flat"}
            _gl_loc_ids = set()
            for _entry in _gl_classes:
                if isinstance(_entry, dict):
                    _loc_id = (_entry.get("location", "") or "").strip().lower()
                    _classif = (_entry.get("classification", "") or "").lower()
                    if any(_sk in _classif for _sk in _skip_classes):
                        continue
                    if _loc_id and _loc_id not in ("", "n/a", "all", "various"):
                        _gl_loc_ids.add(_loc_id)
            # Dedup designated_premises before counting — carrier files can list
            # the same premises with address variants/typos (e.g. "3580 SW 38th
            # Avenue" vs "3580 SW 39th Avenue, ... 34474-9999" on the same hotel).
            _dp_norms = []
            for _dp in _gl_premises:
                if not isinstance(_dp, str) or len(_dp.strip()) < 5:
                    continue
                _dpn = _normalize_addr(_dp)
                if not any(_dpn == _x or _fuzzy_addr_match(_dpn, _x) for _x in _dp_norms):
                    _dp_norms.append(_dpn)
            _loc_count = max(len(_gl_loc_ids), len(_dp_norms))
        if _loc_count > 0:
            add_formatted_paragraph(doc,
                f"Schedule of Locations: {_loc_count} locations are covered under this policy. "
                "See the Schedule of Locations section for the complete list with addresses.",
                size=9, italic=True, color=CHARCOAL, space_before=6, space_after=6)

    # Covered Locations (GL and GL alt variants) - backup list of liability locations from GL quote
    if coverage_key in ("general_liability", "general_liability_alt_1", "general_liability_alt_2"):
        import re as _re_gl
        gl_loc_list = []
        gl_loc_seen = set()
        def _gl_loc_already_seen(addr_norm):
            """Check if addr is already in gl_loc_seen using fuzzy matching.
            Handles city/state format differences between GL and SOV addresses."""
            if addr_norm in gl_loc_seen:
                return True
            for existing in gl_loc_seen:
                if _fuzzy_addr_match(addr_norm, existing):
                    return True
            # Compare house number + first 2 street words to handle format differences
            # e.g. "5370 CLEARWATER CT BEAUMONT TX" vs "5370 CLEARWATER CT BEAUMONT TEXAS 77705"
            import re as _re_dup
            m_new = _re_dup.match(r'^(\d+)\s+(.+)', addr_norm)
            if m_new:
                new_num = m_new.group(1)
                new_words = m_new.group(2).split()[:2]
                for existing in gl_loc_seen:
                    m_ex = _re_dup.match(r'^(\d+)\s+(.+)', existing)
                    if m_ex and m_ex.group(1) == new_num:
                        ex_words = m_ex.group(2).split()[:2]
                        if new_words == ex_words:
                            return True
            return False
        # Source 1: designated_premises array (PRIMARY - extracted by GPT)
        for dp_addr in cov.get("designated_premises", []):
            if not isinstance(dp_addr, str) or not dp_addr.strip() or len(dp_addr.strip()) < 5:
                continue
            addr_norm = _normalize_addr(dp_addr)
            if not _gl_loc_already_seen(addr_norm):
                gl_loc_seen.add(addr_norm)
                gl_loc_list.append({
                    "address": dp_addr.strip(),
                    "brand": "",
                    "classification": "",
                })
        # Source 2: schedule_of_classes addresses
        for entry in cov.get("schedule_of_classes", []):
            if isinstance(entry, dict):
                addr = entry.get("address", "") or entry.get("location", "")
                if addr and addr.strip():
                    addr_norm = _normalize_addr(addr)
                    if not _gl_loc_already_seen(addr_norm):
                        gl_loc_seen.add(addr_norm)
                        brand = entry.get("brand_dba", "") or ""
                        classification = entry.get("classification", "") or ""
                        gl_loc_list.append({
                            "address": addr.strip(),
                            "brand": brand.strip(),
                            "classification": classification.strip(),
                        })
        # Source 3: CG2144/NXLL110 designated premises forms (fallback)
        for form in cov.get("forms_endorsements", []):
            if not isinstance(form, dict):
                continue
            desc = (form.get("description", "") or "").upper()
            if not any(kw in desc for kw in ["DESIGNATED PREMISES", "CG 21 44", "CG2144", "NXLL110", "NXLL 110", "LIMITATION OF COVERAGE"]):
                continue
            addr_pattern = _re_gl.findall(r'\d+\)\s*(.+?)(?=\s*\d+\)|$)', desc, _re_gl.DOTALL)
            if not addr_pattern:
                addr_pattern = [a.strip() for a in _re_gl.split(r'[;\n]', desc) if _re_gl.search(r'\d+\s+\w+', a.strip())]
            for raw_addr in addr_pattern:
                raw_addr = raw_addr.strip().rstrip(',')
                if not raw_addr or len(raw_addr) < 5:
                    continue
                addr_norm = _normalize_addr(raw_addr)
                if not _gl_loc_already_seen(addr_norm):
                    gl_loc_seen.add(addr_norm)
                    gl_loc_list.append({
                        "address": raw_addr.strip(),
                        "brand": "",
                        "classification": "",
                    })
        
        # Source 4: LAST-RESORT fallback — only used if the GL carrier's quote
        # produced ZERO covered locations from any of the preceding sources.
        # Previously this padded to match SOV count, which incorrectly merged
        # split-panel GL placements (e.g., Southlake on 1 location) with the
        # full SOV. Each carrier's covered-locations list must reflect its own
        # quote schedule, not the SOV.
        sov_data = data.get("sov_data")
        if not gl_loc_list:
            all_locs = data.get("locations", [])
            if sov_data and sov_data.get("locations"):
                for sov_loc in sov_data["locations"]:
                    addr = sov_loc.get("address", "")
                    if not addr or len(addr.strip()) < 5:
                        continue
                    addr_norm = _normalize_addr(addr)
                    if not _gl_loc_already_seen(addr_norm):
                        gl_loc_seen.add(addr_norm)
                        corp = (sov_loc.get("corporate_name") or sov_loc.get("client_name") or "").strip()
                        dba = (sov_loc.get("dba") or sov_loc.get("hotel_flag") or "").strip()
                        # Handle "Corp LLC dba Brand" in dba field
                        if not corp and dba and " dba " in dba.lower():
                            import re as _re_dba
                            parts = _re_dba.split(r'\s+dba\s+', dba, flags=_re_dba.IGNORECASE)
                            if len(parts) == 2:
                                corp = parts[0].strip()
                                dba = parts[1].strip()
                        brand = f"{corp} / {dba}" if corp and dba else (corp or dba or "")
                        gl_loc_list.append({
                            "address": addr.strip(),
                            "brand": brand,
                            "classification": "",
                        })
                logger.info(f"GL covered locations: empty quote schedule — used SOV fallback, {len(gl_loc_list)} locations")
            elif all_locs:
                for loc in all_locs:
                    addr = loc.get("address", "")
                    if not addr or len(addr.strip()) < 5:
                        continue
                    addr_norm = _normalize_addr(addr)
                    if not _gl_loc_already_seen(addr_norm):
                        gl_loc_seen.add(addr_norm)
                        name = loc.get("name", "") or loc.get("corporate_entity", "") or ""
                        gl_loc_list.append({
                            "address": addr.strip(),
                            "brand": name.strip(),
                            "classification": "",
                        })

        # Cross-reference GL locations with SOV to pull Corporate Name - DBA
        sov_data = data.get("sov_data")
        if sov_data and sov_data.get("locations"):
            for gl_loc in gl_loc_list:
                if gl_loc["brand"]:  # Already has a brand, skip
                    continue
                gl_addr_norm = _normalize_addr(gl_loc["address"])
                if not gl_addr_norm:
                    continue
                for sov_loc in sov_data["locations"]:
                    sov_addr_norm = _normalize_addr(sov_loc.get("address", ""))
                    if not sov_addr_norm:
                        continue
                    # Use fuzzy address matching (handles typos, abbreviations, house# tolerance)
                    if _fuzzy_addr_match(gl_addr_norm, sov_addr_norm):
                        corp = (sov_loc.get("corporate_name", "") or "").strip()
                        dba = (sov_loc.get("dba", "") or sov_loc.get("hotel_flag", "") or "").strip()
                        if corp and dba:
                            gl_loc["brand"] = f"{corp} - {dba}"
                        elif dba:
                            gl_loc["brand"] = dba
                        elif corp:
                            gl_loc["brand"] = corp
                        break

        # Fallback when no SOV is available: cross-reference against extracted locations[]
        # (HotelBound override populates corporate_entity + dba), then against client_info.
        _all_locs = data.get("locations") or []
        for gl_loc in gl_loc_list:
            if gl_loc["brand"]:
                continue
            gl_addr_norm = _normalize_addr(gl_loc["address"])
            if not gl_addr_norm:
                continue
            for extr_loc in _all_locs:
                if not isinstance(extr_loc, dict):
                    continue
                extr_addr_norm = _normalize_addr(extr_loc.get("address", ""))
                if extr_addr_norm and _fuzzy_addr_match(gl_addr_norm, extr_addr_norm):
                    corp = (extr_loc.get("corporate_entity", "") or "").strip()
                    dba = (extr_loc.get("dba", "") or extr_loc.get("name", "") or "").strip()
                    if dba.lower() in ("hotel/motel", "hotel", "motel", "hotel or motel", "pending"):
                        dba = ""
                    if corp and dba:
                        gl_loc["brand"] = f"{corp} - {dba}"
                    elif dba:
                        gl_loc["brand"] = dba
                    elif corp:
                        gl_loc["brand"] = corp
                    break

        # Final fallback: client_info for the single-location case.
        _ci = data.get("client_info") or {}
        _ci_corp = (_ci.get("named_insured") or "").strip()
        _ci_dba = (_ci.get("dba") or "").strip()
        if _ci_corp or _ci_dba:
            _ci_brand = ""
            if _ci_corp and _ci_dba:
                _ci_brand = f"{_ci_corp} - {_ci_dba}"
            elif _ci_dba:
                _ci_brand = _ci_dba
            elif _ci_corp:
                _ci_brand = _ci_corp
            for gl_loc in gl_loc_list:
                if not gl_loc["brand"] and _ci_brand:
                    gl_loc["brand"] = _ci_brand
        
        if gl_loc_list:
            add_subsection_header(doc, "Covered Locations")
            add_formatted_paragraph(doc, 
                "The following locations are covered under this General Liability policy "
                "as identified on the carrier quote:",
                size=9, italic=True, color=CHARCOAL)
            headers = ["#", "Address", "Corporate Name / DBA"]
            rows = []
            for i, loc in enumerate(gl_loc_list, 1):
                rows.append([
                    str(i),
                    loc["address"],
                    loc["brand"],
                ])
            L = WD_ALIGN_PARAGRAPH.LEFT
            create_styled_table(doc, headers, rows,
                              col_widths=[0.4, 3.5, 3.6],
                              header_size=9, body_size=8,
                              header_alignments={0: L, 1: L, 2: L})


def generate_confirmation_to_bind(doc, data):
    """Section 14: Confirmation to Bind Agreement"""
    add_page_break(doc)
    add_section_header(doc, "Confirmation to Bind Agreement")
    
    # Show effective date prominently
    effective_date = data.get("client_info", {}).get("effective_date", "")
    _date_formats = ["%m/%d/%Y", "%m-%d-%Y", "%Y-%m-%d", "%m/%d/%y", "%m-%d-%y", "%B %d, %Y", "%b %d, %Y"]
    for _fmt in _date_formats:
        try:
            _ed = datetime.datetime.strptime(effective_date.strip(), _fmt)
            effective_date = _ed.strftime("%B %d, %Y")
            break
        except (ValueError, TypeError):
            continue
    if effective_date:
        add_formatted_paragraph(doc, f"Effective Date: {effective_date}", size=12,
                               color=ELECTRIC_BLUE, bold=True, space_after=8)
    
    add_formatted_paragraph(doc,
        "By signing below, the undersigned authorized representative of the Applicant confirms "
        "the following statements and authorizes HUB International to bind the coverages as outlined "
        "in this proposal, subject to the terms and conditions of the respective policies.",
        size=10, space_after=6)
    
    # Application Statements
    add_subsection_header(doc, "Application Statements")
    
    statements = [
        "The information provided in the applications and supplemental materials is true, accurate, and complete to the best of my knowledge.",
        "I understand that any material misrepresentation or omission may void coverage or result in denial of claims.",
        "I have reviewed the proposed coverages, limits, deductibles, and premiums outlined in this proposal.",
        "I understand that the coverages described herein are subject to the terms, conditions, and exclusions of the actual policies issued.",
        "I authorize HUB International to bind the coverages as outlined in this proposal on behalf of the named insured(s).",
        "I understand that subjectivities, if any, must be satisfied within the timeframes specified or coverage may be subject to cancellation.",
        "I acknowledge that surplus lines placements, if any, are not covered by state guaranty funds.",
        "I have been offered Terrorism Risk Insurance Act (TRIA) coverage and have made my election as indicated in this proposal.",
        "I understand that additional policies are available and recommended which include Equipment Breakdown (power surges, electrical arcing, mechanical failure), Employment Practices Liability (excluded by the liability carrier), Pollution (claims such as mold and legionella), Cyber, Flood, Earthquake, and Deductible Buy Downs. If you would like to get these options quoted please request in writing to the producer or account executive."
    ]
    
    for i, stmt in enumerate(statements, 1):
        add_formatted_paragraph(doc, f"{i}. {stmt}", size=9, space_after=2)
    
    # Underwriting Confirmations (True/False checkmarks)
    # Patch AA: start Underwriting Confirmations on a fresh page so the
    # True/False table and the signature block stay together instead of the
    # signature splitting onto its own page mid-section.
    add_page_break(doc)
    add_subsection_header(doc, "Underwriting Confirmations")
    add_formatted_paragraph(doc,
        "The insured confirms the following by checking True or False:",
        size=10, space_after=6)
    
    confirmations = [
        "No prior losses for abuse & molestation, assault & battery, or human trafficking.",
        "Pest control service contract including bed bug prevention / detection.",
        "No homeless or government shelters.",
        "Human trafficking awareness program (annual training all employees).",
        "Background checks on all employees.",
    ]
    
    # Create a table with columns: #, Confirmation, True, False
    conf_table = doc.add_table(rows=len(confirmations) + 1, cols=4)
    conf_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    
    # Header row
    header_cells = conf_table.rows[0].cells
    for ci, (hdr_text, hdr_width) in enumerate([
        ("#", Inches(0.4)), ("Confirmation", Inches(5.0)),
        ("True", Inches(0.8)), ("False", Inches(0.8))
    ]):
        header_cells[ci].width = hdr_width
        p = header_cells[ci].paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(hdr_text)
        run.font.size = Pt(9)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        run.font.name = "Calibri"
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci >= 2 else WD_ALIGN_PARAGRAPH.LEFT
        # Blue background for header
        shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{CLASSIC_BLUE_HEX}" w:val="clear"/>')
        header_cells[ci]._tc.get_or_add_tcPr().append(shading_elm)
    
    # Data rows
    for ri, conf_text in enumerate(confirmations):
        row_cells = conf_table.rows[ri + 1].cells
        # Row number
        p = row_cells[0].paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(str(ri + 1))
        run.font.size = Pt(9)
        run.font.name = "Calibri"
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Confirmation text
        p = row_cells[1].paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(conf_text)
        run.font.size = Pt(9)
        run.font.name = "Calibri"
        
        # True checkbox
        p = row_cells[2].paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("\u2610")  # ☐ empty checkbox
        run.font.size = Pt(12)
        run.font.name = "Calibri"
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # False checkbox
        p = row_cells[3].paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run("\u2610")  # ☐ empty checkbox
        run.font.size = Pt(12)
        run.font.name = "Calibri"
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Alternate row shading
        if ri % 2 == 0:
            for cell in row_cells:
                shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F2F6FA" w:val="clear"/>')
                cell._tc.get_or_add_tcPr().append(shading_elm)
    
    add_formatted_paragraph(doc, "", space_after=6)  # spacer
    
    # Earned premium / cancellation disclaimer - small font, bold, red
    _add_earned_premium_disclaimer(doc)
    
    # Signature block
    add_formatted_paragraph(doc, "", space_before=6)
    sig_table = doc.add_table(rows=5, cols=2)
    sig_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    
    sig_fields = [
        ("Authorized Signature:", ""),
        ("Printed Name:", ""),
        ("Title:", ""),
        ("Date:", ""),
        ("Company:", "")
    ]
    
    for i, (label, val) in enumerate(sig_fields):
        cell_label = sig_table.rows[i].cells[0]
        cell_label.width = Inches(2.0)
        p = cell_label.paragraphs[0]
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(label)
        run.font.size = Pt(10)
        run.font.color.rgb = CLASSIC_BLUE
        run.font.bold = True
        run.font.name = "Calibri"
        
        cell_val = sig_table.rows[i].cells[1]
        cell_val.width = Inches(5.0)
        p = cell_val.paragraphs[0]
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="4" w:space="1" w:color="{CLASSIC_BLUE_HEX}"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)


# --- Earned Premium Disclaimer (shared between Payment Options and Confirmation to Bind) ---
_EARNED_PREMIUM_DISCLAIMER = (
    "All insurance policies, including but not limited to property, general liability, "
    "umbrella/excess liability, and ancillary coverages, may be subject to minimum earned premiums "
    "as determined by the issuing carrier. Property policies frequently carry hurricane or named storm "
    "minimum earned premiums, which may require a significant portion of the annual premium to be fully "
    "earned regardless of the policy\u2019s cancellation or replacement date. Liability and umbrella/excess "
    "policies may also carry minimum earned premium provisions that limit or eliminate premium refunds "
    "upon cancellation.\n\n"
    "Additionally, most policies \u2014 both admitted and non-admitted (surplus lines) \u2014 are subject to "
    "short rate cancellation penalties if cancelled mid-term at the insured\u2019s request. Policy fees, "
    "inspection fees, and membership or association fees are typically fully earned at inception and "
    "non-refundable regardless of cancellation.\n\n"
    "These provisions vary by carrier, program, and policy form. Clients should carefully consider the "
    "financial implications of any mid-term policy changes, cancellations, or carrier transitions, as "
    "premium refunds may be limited or unavailable. HUB recommends reviewing all earned premium and "
    "cancellation provisions with your service team prior to binding or making any policy changes."
)

def _add_earned_premium_disclaimer(doc):
    """Add the earned premium disclaimer in small bold red font."""
    RED = RGBColor(0xCC, 0x00, 0x00)
    for para_text in _EARNED_PREMIUM_DISCLAIMER.split("\n\n"):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(para_text.strip())
        run.font.size = Pt(6.5)
        run.font.bold = True
        run.font.color.rgb = RED
        run.font.name = "Calibri"


def generate_electronic_consent(doc):
    """Section 15: Electronic Documents Consent"""
    add_page_break(doc)
    add_section_header(doc, "Electronic Documents Consent")
    
    add_formatted_paragraph(doc,
        "By signing below, I consent to receive insurance policy documents, endorsements, "
        "certificates of insurance, notices of cancellation, renewal notices, and other "
        "insurance-related documents electronically from HUB International and/or the "
        "insurance carriers providing coverage.",
        size=11, space_after=10)
    
    add_formatted_paragraph(doc,
        "I understand that I may withdraw this consent at any time by providing written "
        "notice to my HUB International representative, and that I may request paper "
        "copies of any documents at no additional charge.",
        size=11, space_after=15)
    
    # Signature line
    sig_table = doc.add_table(rows=3, cols=2)
    for i, label in enumerate(["Authorized Signature:", "Printed Name:", "Date:"]):
        cell = sig_table.rows[i].cells[0]
        cell.width = Inches(2.0)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(8)
        run = p.add_run(label)
        run.font.size = Pt(11)
        run.font.color.rgb = CLASSIC_BLUE
        run.font.bold = True
        run.font.name = "Calibri"
        
        cell_val = sig_table.rows[i].cells[1]
        cell_val.width = Inches(5.0)
        p = cell_val.paragraphs[0]
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(8)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="4" w:space="1" w:color="{CLASSIC_BLUE_HEX}"/>'
            f'</w:pBdr>'
        )
        pPr.append(pBdr)


def generate_carrier_rating(doc, data):
    """Section 16: Carrier Rating"""
    add_page_break(doc)
    add_section_header(doc, "Carrier Ratings Summary")
    
    add_formatted_paragraph(doc,
        "AM Best is a full-service credit rating organization dedicated to serving the insurance "
        "industry. AM Best ratings provide an independent third-party evaluation of an insurer's "
        "financial strength and ability to meet its ongoing insurance policy and contract obligations.",
        size=11, space_after=10)
    
    # Build carrier rating table from all coverages
    coverages = data.get("coverages", {})
    carriers_seen = {}
    coverage_names = {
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
        "excess_liquor_liability": "Excess Liquor Liability",
        "excess_liability": "Excess Liability",
        "excess": "Excess Liability",
        "workers_comp": "Workers Compensation",
        "workers_compensation": "Workers Compensation",
        "workers_compensation_alt_1": "Workers Comp (Option 2)",
        "commercial_auto": "Commercial Auto",
        "terrorism": "Terrorism / TRIA",
        "cyber": "Cyber Liability",
        "cyber_alt_1": "Cyber (Option 2)",
        "epli": "Employment Practices Liability",
        "crime": "Crime",
        "flood": "Flood",
        "wind": "Wind / Named Storm",
        "inland_marine": "Inland Marine",
        "equipment_breakdown": "Equipment Breakdown",
        "liquor_liability": "Liquor Liability",
        "innkeepers_liability": "Innkeepers Liability",
        "environmental": "Environmental / Pollution",
        "workplace_violence": "Workplace Violence",
        "garage_keepers": "Garage Keepers",
        "enviro_pack": "Enviro Pack",
        "wind_deductible_buydown": "Wind Deductible Buy Down",
        "earthquake": "Earthquake",
        "pollution": "Pollution Liability",
        "abuse_molestation": "Sexual Abuse & Molestation",
        "active_assailant": "Active Assailant",
        "deductible_buydown": "Deductible Buy Down",
    }
    # Dynamically relabel secondary GL quotes by carrier (see _gl_alt_label).
    if "general_liability_alt_1" in coverages:
        coverage_names["general_liability_alt_1"] = _gl_alt_label(coverages, "general_liability_alt_1", 2)
    if "general_liability_alt_2" in coverages:
        coverage_names["general_liability_alt_2"] = _gl_alt_label(coverages, "general_liability_alt_2", 3)
    for _pa_key, _pa_n in (("property_alt_1", 2), ("property_alt_2", 3)):
        if _pa_key in coverages:
            coverage_names[_pa_key] = _alt_label(coverages, _pa_key, "Property", _pa_n)
    coverage_names = _name_every_quote(coverages, coverage_names)   # 4th property quote, 2nd liquor quote ...

    for key, display_name in coverage_names.items():
        cov = coverages.get(key)
        if cov:
            carrier = _clean_carrier_name(cov.get("carrier", ""))
            if carrier and carrier not in carriers_seen:
                rating = cov.get("am_best_rating", "N/A")
                if not rating or rating == "N/A":
                    looked_up = lookup_am_best(carrier)
                    if looked_up:
                        rating = looked_up
                carriers_seen[carrier] = {
                    "rating": rating,
                    "admitted": "Admitted" if cov.get("carrier_admitted", True) else "Non-Admitted",
                    "coverages": [display_name]
                }
            elif carrier in carriers_seen:
                carriers_seen[carrier]["coverages"].append(display_name)
    
    if carriers_seen:
        headers = ["Carrier", "AM Best Rating", "Admitted Status", "Coverages"]
        rows = []
        for carrier, info in carriers_seen.items():
            rows.append([carrier, info["rating"], info["admitted"], ", ".join(info["coverages"])])
        if carrier_names.active():
            # one row per carrier still, named by the lines it writes
            create_styled_table(doc, ["Coverages", "AM Best Rating", "Admitted Status"],
                                [[r[3], r[1], r[2]] for r in rows],
                                col_widths=[4.0, 2.0, 1.5], header_size=10, body_size=10)
        else:
            create_styled_table(doc, headers, rows,
                              col_widths=[2.5, 1.2, 1.3, 2.5],
                              header_size=10, body_size=10)


def generate_general_statement(doc):
    """Section 17: General Statement"""
    add_page_break(doc)
    add_section_header(doc, "General Statement")
    
    sections = [
        ("Important Notice", "This proposal of insurance is provided for informational purposes only and does not constitute a binder of insurance. Coverage is not effective until confirmed in writing by the insurance carrier. The actual terms, conditions, and exclusions of coverage will be governed by the policies as issued. Please review your policies carefully upon receipt and report any discrepancies to your HUB International representative immediately."),
        ("Proposal Limitations", "This proposal is based on the information provided to us and the coverages available at the time of preparation. Insurance markets, rates, and terms are subject to change. HUB International makes no guarantee that the proposed coverages, limits, or premiums will remain available at the time of binding."),
        ("Claims Reporting", "All claims and potential claims should be reported immediately to your HUB International representative and directly to the applicable insurance carrier. Failure to report claims promptly may jeopardize coverage."),
        ("Policy Review", "We strongly recommend that you review all insurance policies upon receipt to ensure they accurately reflect the coverages intended. Any errors or omissions should be reported to your HUB International representative within 30 days of policy receipt."),
        ("Surplus Lines Notice", "Certain coverages in this proposal may be placed with surplus lines carriers. Surplus lines carriers are not members of state guaranty funds, and in the event of insolvency, claims may not be covered by state guaranty fund protection. Surplus lines placements are subject to surplus lines taxes and fees as required by applicable state law."),
    ]
    
    for title, text in sections:
        add_subsection_header(doc, title)
        add_formatted_paragraph(doc, text, size=10, space_after=6)


def generate_property_definitions(doc):
    """Section 18: Property Coverage Definitions"""
    add_page_break(doc)
    add_section_header(doc, "Property Coverage Definitions")
    
    definitions = [
        ("Actual Cash Value (ACV)", "The cost to repair or replace damaged property with material of like kind and quality, less depreciation."),
        ("Replacement Cost", "The cost to repair or replace damaged property with material of like kind and quality, without deduction for depreciation."),
        ("Agreed Value", "A predetermined value agreed upon by the insurer and insured, eliminating the coinsurance penalty."),
        ("Coinsurance", "A provision requiring the insured to carry insurance equal to a specified percentage of the property's value. Failure to maintain adequate limits may result in a penalty at the time of loss."),
        ("Business Income", "Coverage for loss of income sustained due to the necessary suspension of operations during the period of restoration following a covered loss."),
        ("Extra Expense", "Coverage for expenses incurred to avoid or minimize the suspension of business operations following a covered loss."),
        ("Ordinance or Law", "Coverage for the increased cost of construction due to enforcement of building codes or ordinances following a covered loss."),
        ("Equipment Breakdown", "Coverage for loss or damage to covered equipment caused by mechanical breakdown, electrical arcing, or other covered causes."),
        ("Flood", "Coverage for direct physical loss or damage caused by flood, as defined in the policy. Flood coverage may be subject to separate limits, deductibles, and waiting periods."),
        ("Earthquake", "Coverage for direct physical loss or damage caused by earthquake or earth movement. Subject to separate limits and deductibles."),
        ("Named Storm", "A storm system that has been designated a tropical storm or hurricane by the National Weather Service. Named storm deductibles typically apply as a percentage of insured values."),
        ("Mold", "Mold damage is typically excluded or subject to limited coverage under standard property policies."),
        ("Terrorism", "Coverage for acts of terrorism as defined by the Terrorism Risk Insurance Act (TRIA). See TRIA Disclosure section for details."),
    ]
    
    for term, definition in definitions:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = Pt(13)
        run_term = p.add_run(f"{term}: ")
        run_term.font.size = Pt(10)
        run_term.font.color.rgb = ELECTRIC_BLUE
        run_term.font.bold = True
        run_term.font.name = "Calibri"
        run_def = p.add_run(definition)
        run_def.font.size = Pt(10)
        run_def.font.color.rgb = CLASSIC_BLUE
        run_def.font.name = "Calibri"


def generate_how_we_get_paid(doc):
    """Section 19: How We Get Paid"""
    add_page_break(doc)
    add_section_header(doc, "How We Get Paid")
    
    add_formatted_paragraph(doc,
        "HUB International takes pride in the services our brokerages provide to you, our client, "
        "for insurance and risk management programs. For our efforts we are compensated in a variety "
        "of ways, primarily in the form of commissions and contingency amounts paid by insurance "
        "companies and, in some cases, fees paid by clients or third parties. The means by which we "
        "are compensated are described below.",
        size=10, space_after=10)
    
    add_subsection_header(doc, "Commission income")
    add_formatted_paragraph(doc,
        "Commission, normally calculated as a percentage of the premium paid to the insurer for the "
        "specific policy, is paid to us by the insurer to distribute and service your insurance policy. "
        "Our commission is included in the premium paid by you. The individuals at HUB International "
        "who place and service your insurance may be paid compensation that varies directly with the "
        "commissions we receive.",
        size=10, space_after=6)
    
    add_subsection_header(doc, "Contingency income")
    add_formatted_paragraph(doc,
        "We also receive income through contingency arrangements with most insurers. They are called "
        "\"contingent\" because to qualify for payment we normally need to meet certain criteria, usually "
        "measured on an annual basis. Contingency arrangements vary, but payment under these agreements "
        "is normally the result of growing the business by attracting new customers, helping the insurance "
        "company gather and assess underwriting information and/or working to renew the policies of "
        "existing insureds. There is currently no meaningful method to determine the exact impact that "
        "any particular insurance policy has on contingency arrangements. However, brokers tend to receive "
        "higher contingency payments when they grow their business and retain clients through better service. "
        "In other words, the amount of earned contingency income depends on the overall size and/or "
        "profitability of all of a group of accounts, as opposed to the placement or profitability of any "
        "particular insurance policy. For this reason, the individuals involved in placing or servicing "
        "insurance are rarely, if ever, compensated directly for the contingent income that we receive.",
        size=10, space_after=6)
    
    add_formatted_paragraph(doc,
        "Please also feel free to ask any questions about our compensation generally, or as to your "
        "specific insurance proposal or placement, by contacting your HUB broker or customer service "
        "representative directly, or by calling our client hotline at 1-866-857-4073.",
        size=10, space_after=10)
    
    add_subsection_header(doc, "Privacy Policy")
    add_formatted_paragraph(doc,
        "To view our privacy policy, please visit: www.hubinternational.com/about-us/privacy-policy/",
        size=10)


def generate_hub_advantage(doc):
    """Section 20: The HUB Advantage"""
    add_page_break(doc)
    add_section_header(doc, "Our Commitment — The HUB Advantage")
    
    add_formatted_paragraph(doc,
        "HUB International is dedicated to maintaining and upholding the highest standards of ethical "
        "conduct and integrity in all of our dealings with you, our client. We want to be your trusted "
        "risk advisor, and as such, we need to earn your confidence. So we are making a promise. We call "
        "it The HUB Advantage. Our mission is to make the advantage yours — and this is our commitment.",
        size=10, space_after=10)
    
    commitments = [
        "We strive to secure the most favorable terms from insurers, taking into account all of the circumstances — the risk you need to insure, the cost of insurance, the financial condition of the insurer, the insurer's reputation for service, and any other factors that are specific to your situation.",
        "We are open and honest as to how we are paid for placing your insurance. Our answers to your questions will be forthright and understandable. When we intend to seek a fixed fee for our efforts, we will disclose it to you in writing and obtain your approval prior to coverage being bound.",
        "We comply with the laws of every jurisdiction in which we operate, including those that apply to how insurance brokerages and agencies are paid. If the laws change, we will respond in a timely and appropriate manner.",
    ]
    
    for commitment in commitments:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = Pt(13)
        run = p.add_run(f"• {commitment}")
        run.font.size = Pt(10)
        run.font.color.rgb = CLASSIC_BLUE
        run.font.name = "Calibri"
    
    add_formatted_paragraph(doc,
        "We take our responsibility to our customers very seriously. If at any time you feel that we are "
        "not fulfilling your expectations — that we are not meeting our Client Commitment — please contact "
        "your account executive or call our toll free client hotline at 1-866-857-4073, and your concerns "
        "will be addressed as soon as possible.",
        size=10, space_before=10, space_after=10)
    
    add_formatted_paragraph(doc, "The HUB Advantage", size=14, color=ELECTRIC_BLUE, bold=True,
                           alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_formatted_paragraph(doc, "The privilege is ours, but the advantage is yours.", size=12,
                           color=CLASSIC_BLUE, bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER)


def generate_tria_disclosure(doc):
    """Section 21: TRIA Disclosure"""
    add_page_break(doc)
    add_section_header(doc, "Terrorism Risk Insurance Act (TRIA) Disclosure")
    
    add_formatted_paragraph(doc,
        'You are hereby notified that under the Terrorism Risk Insurance Act, as amended in 2015, '
        'the definition of act of terrorism has changed. As defined in Section 102 (1) of the Act: '
        'The term "act of terrorism" means any act or acts that is certified by the Secretary of the '
        'Treasury — in consultation with the Secretary of Homeland Security, and the Attorney General '
        'of the United States — to be an act of terrorism; to be a violent act or an act that is '
        'dangerous to human life, property, or infrastructure; to have resulted in damage within the '
        'United States, or outside the United States in the case of certain air carriers or vessels or '
        'the premises of a United States mission; and to have been committed by an individual or '
        'individuals as a part of an effort to coerce the civilian population of the United States or '
        'to influence the policy or affect the conduct of the United States Government by coercion.',
        size=10, space_after=10)
    
    add_formatted_paragraph(doc,
        'Under the coverage, any losses resulting from certified acts of terrorism may be partially '
        'reimbursed by the United States Government under a formula established by the Terrorism Risk '
        'Insurance Act, as amended. However, your policy may contain other exclusions which might affect '
        'the coverage, such as an exclusion for nuclear events. Under the formula, the United States '
        'Government generally reimburses 80% beginning on January 1, 2020 of covered terrorism losses '
        'exceeding the statutorily established deductible paid by the insurance company providing the '
        'coverage. The Terrorism Risk Insurance Act, as amended, contains a $100 billion cap that limits '
        'United States government reimbursement as well as insurers\' liability for losses resulting from '
        'certified acts of terrorism when the amount of such losses exceed $100 billion in any one calendar '
        'year. If the aggregate insured losses for all insured exceed $100 billion, your coverage may be reduced.',
        size=10)


def generate_california_licenses(doc):
    """Section 22: California Licenses"""
    add_page_break(doc)
    add_section_header(doc, "California Licenses")
    
    add_formatted_paragraph(doc,
        "The following HUB International entities are licensed in the State of California:",
        size=11, space_after=8)
    
    headers = ["Entity Name", "License Number"]
    rows = [[name, lic] for name, lic in CA_LICENSES]
    create_styled_table(doc, headers, rows, col_widths=[5.5, 2.0],
                       header_size=9, body_size=8)


def generate_coverage_recommendations(doc):
    """Section 23: Coverage Recommendations"""
    add_page_break(doc)
    add_section_header(doc, "Coverage Recommendations")
    
    add_formatted_paragraph(doc,
        "HUB International recommends that you consider the following coverages and risk management "
        "strategies to protect your hospitality business. These recommendations are based on our "
        "extensive experience in the hotel and hospitality insurance industry.",
        size=11, space_after=10)
    
    recommendations = [
        ("Umbrella/Excess Liability", "We recommend maintaining umbrella or excess liability coverage with limits adequate to protect your assets. Hotels face unique liability exposures including guest injuries, swimming pool incidents, and food service operations."),
        ("Cyber Liability", "Hotels collect and store sensitive guest information including credit card numbers, personal identification, and travel details. Cyber liability coverage protects against data breaches, ransomware attacks, and regulatory fines."),
        ("Employment Practices Liability (EPLI)", "Hotels employ large numbers of workers in various roles, creating exposure to employment-related claims including wrongful termination, discrimination, harassment, and wage disputes."),
        ("Crime/Employee Dishonesty", "Hotels handle significant amounts of cash and guest valuables. Crime coverage protects against employee theft, forgery, computer fraud, and funds transfer fraud."),
        ("Flood Insurance", "Standard property policies exclude flood damage. If your properties are located in flood-prone areas, we strongly recommend purchasing separate flood coverage."),
        ("Equipment Breakdown", "Hotels rely heavily on mechanical and electrical equipment including HVAC systems, elevators, kitchen equipment, and laundry facilities."),
        ("Liquor Liability", "If your hotel serves alcohol, liquor liability coverage is essential. This coverage protects against claims arising from the sale, service, or furnishing of alcoholic beverages."),
    ]
    
    for title, text in recommendations:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = Pt(13)
        run_title = p.add_run(f"{title}: ")
        run_title.font.size = Pt(10)
        run_title.font.color.rgb = ELECTRIC_BLUE
        run_title.font.bold = True
        run_title.font.name = "Calibri"
        run_text = p.add_run(text)
        run_text.font.size = Pt(10)
        run_text.font.color.rgb = CLASSIC_BLUE
        run_text.font.name = "Calibri"
    
    add_formatted_paragraph(doc, "", space_before=10)
    add_callout_box(doc,
        "Please discuss these recommendations with your HUB International representative to determine "
        "which coverages are appropriate for your specific operations and risk profile.")


# ─── Extraction output normalisation ──────────────────────────
# The GPT-6 extractor returns JSON nulls where the 5.6 models returned "" / [] / {},
# and sometimes a bare string (or a single object) where a list of objects is
# expected (rating_basis: "Sales", locations: ["123 Main St"]). Nearly every
# renderer below reads the data with .get() / .strip() assumptions, so the shape
# is normalised once here, in place, before anything is rendered.

# keys whose value is a list of rows at coverage level (and, where it matters,
# the field a bare string in that list is promoted into)
_SAN_ROW_LISTS = {
    "limits": "description", "deductibles": "description", "forms_endorsements": "description",
    "additional_coverages": "description", "exclusions": "description", "subjectivities": None,
    "conditions": "description", "endorsements": "description", "sublimits": "description",
    "extensions": "description", "coverage_limits": "description", "warrants": "description",
    "coinsurance": "description", "rating_basis": "classification",
    "schedule_of_classes": "classification", "schedule_of_hazards": "classification",
    "sov": "location", "schedule_of_values": "location", "coverage_by_location": "location",
    "designated_premises": "address", "locations": "address", "named_insureds": "name",
    "additional_named_insureds": "name", "additional_insureds": "name",
    "additional_interests": "name", "underlying": "coverage", "underlying_insurance": "coverage",
    "tower_structure": "layer_description", "policy_attachments": "description",
    "vehicle_schedule": "description", "vehicles": "description", "drivers": "name",
    "insuring_clauses": "description", "insuring_agreements": "description",
    "payment_options": "terms", "warnings": None, "premium_development": "item",
}
# keys that are always dicts
_SAN_DICT_KEYS = frozenset({"client_info", "coverages", "expiring_premiums", "expiring_details",
                            "summary", "totals", "forms_audit", "sov_data"})
# keys read as strings somewhere in the renderers (None -> "")
_SAN_STR_KEYS = frozenset({
    "address", "am_best_rating", "basis", "bpp_value", "brand_dba", "carrier", "city", "class_code",
    "classification", "client_name", "code", "condition", "consequence", "corporate_entity",
    "corporate_name", "coverage", "coverage_type", "dba", "deductible", "defense_basis",
    "description", "effective_date", "expiration_date", "exposure", "exposure_basis", "form_number",
    "garage_location", "gl_deductible", "hotel", "hotel_flag", "insured", "insured_location",
    "label", "layer", "layer_description", "limit", "limitation", "location", "make", "mep",
    "model", "name", "name_address", "named_insured", "occupancy", "payroll", "percentage",
    "premise", "rate", "relationship", "retention", "state", "terms", "total_sales", "type",
    "valuation", "vin", "year", "zip", "notes", "policy_number", "policy_term", "entity_type",
    "mailing_address", "property_name", "edition", "title", "comment", "status", "reason",
})
# keys that are strings inside rows but a list at coverage level
_SAN_LIST_AT_COVERAGE_ONLY = frozenset({"limits"})

# ── No all-caps text in a proposal (Stefan, Oct 6 2026) ──────────────────────
# Carrier quotes shout (SOUTHLAKE SPECIALTY INSURANCE COMPANY, 2445 NORTH AIRPORT
# PLAZA ROAD, THE COMPANY MAY WITHDRAW THIS QUOTATION ...) and the extractor copies
# them verbatim. Every data string is re-cased once here before rendering: short
# strings in title case, long ones in sentence case, acronyms and brand spellings
# preserved. Keys that carry codes are never touched.
_SAN_RAW_KEYS = frozenset({
    "form_number", "am_best_rating", "class_code", "code", "vin", "zip", "policy_number",
    "edition", "year", "rate", "state", "effective_date", "expiration_date", "policy_term",
    "percentage", "status",
})
_PC_SMALL_WORDS = frozenset({
    "a", "an", "the", "and", "or", "nor", "but", "of", "on", "in", "at", "to", "by", "for",
    "from", "with", "as", "per", "vs", "via", "into", "onto", "upon", "over", "under",
})
# all-caps tokens that stay exactly as written (acronyms, abbreviations)
_PC_ACRONYMS = frozenset({
    "USD", "LLC", "LLP", "LLLP", "LP", "PLC", "PLLC", "DBA", "USA", "US", "UK", "TIV", "TRIA", "OFAC",
    "EPLI", "EPL", "GL", "CGL", "BOP", "CPP", "ACV", "RCV", "BI", "BIPD", "PD", "EB", "ISO",
    "NFIP", "FEMA", "EIFS", "HVAC", "UM", "UIM", "PIP", "CSL", "AOP", "WC", "SIR", "MEP",
    "TPA", "ATM", "IT", "VIN", "ID", "TBD", "HNOA", "HNO", "XS", "RMS", "AIR", "ESP", "SRL", "ACORD", "ERISA", "PFAS",
    "AIG", "CNA", "QBE", "AXA", "XL", "RSUI", "USLI", "CRC", "RT", "HDI", "MSIG", "AWAC",
    "IPFS", "ACE", "RLI", "AXIS", "ICW", "USAA", "SCOR", "HIIG", "HSIC", "IAT", "ISMIE",
    "AFCO", "BRIT", "CFC", "CUE", "DUAL", "GAIC", "IFG", "JLT", "KBIC", "LIU", "MSI", "NAS",
    "NIP", "NSM", "PMA", "RPS", "SES", "TDC", "UCPC", "WKFC", "XLS", "ARC", "NW", "NE", "SW",
    "SE", "N", "S", "E", "W", "II", "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII", "XIII",
    "XIV", "XV", "A&B", "A&M", "D&O", "E&O", "E&S", "P&C", "B&M", "M&E", "O&L", "T&C", "H&N",
    "N/A", "PA", "DE", "FL", "GA", "AL", "AZ", "AR", "CA", "CO", "CT", "HI", "IL", "IN", "IA",
    "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO", "MT", "NV", "NH", "NJ", "NM",
    "NY", "NC", "ND", "OH", "OK", "OR", "RI", "SC", "SD", "TN", "TX", "UT", "VT", "VA", "WA",
    "WV", "WI", "WY", "DC", "PR", "AK", "ID", "NE",
})
# brand spellings the title-case rule would get wrong
_PC_SPECIAL = {
    "AMWINS": "AmWINS", "AMTRUST": "AmTrust", "AMGUARD": "AmGUARD", "PARTNERRE": "PartnerRe",
    "SWISSRE": "SwissRe", "GUIDEONE": "GuideOne", "STARSTONE": "StarStone", "MCGOWAN": "McGowan",
    "MCLARENS": "McLarens", "LLOYD'S": "Lloyd's", "LLOYDS": "Lloyd's", "INC": "Inc", "INC.": "Inc.",
    "CORP": "Corp", "CORP.": "Corp.", "CO.": "Co.", "LTD": "Ltd", "LTD.": "Ltd.", "D/B/A": "d/b/a",
    "LAQUINTA": "LaQuinta", "WYNDHAM": "Wyndham", "IHG": "IHG", "MGM": "MGM", "JW": "JW",
    "AC": "AC", "DOUBLETREE": "DoubleTree", "TOWNEPLACE": "TownePlace", "SPRINGHILL": "SpringHill",
    "HOMEWOOD": "Homewood", "HOME2": "Home2", "TRU": "Tru", "MOXY": "Moxy", "AVID": "avid",
    "EVEN": "EVEN", "VOCO": "voco", "QUINTA": "Quinta", "MCDONALD'S": "McDonald's",
}
_PC_STATE_CODES = frozenset({
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA", "HI", "ID", "IL", "IN", "IA", "KS",
    "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ", "NM", "NY",
    "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC", "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV",
    "WI", "WY", "DC", "PR",
})
_PC_TWO_LETTER_WORDS = frozenset({
    "is", "if", "be", "do", "so", "up", "we", "it", "no", "go", "he", "me", "my", "am", "us",
})
_PC_NAME_PARTICLES = frozenset({"LA", "DE", "DU", "LE", "EL", "ST", "MT", "FT", "PT"})
_PC_ZIP_RE = re.compile(r"^\d{5}(?:-\d{4})?,?$")
_PC_CENTS_RE = re.compile(r"(\$\s?\d{1,3}(?:,\d{3})+|\$\s?\d+)\.00(?!\d)")
_PC_CAPS_RUN_RE = re.compile(
    r"(?<![A-Za-z0-9])(?:[A-Z][A-Z&'./-]*[A-Z](?:\s+[A-Z][A-Z&'./-]*[A-Z])+|[A-Z][A-Z&'./-]{2,}[A-Z])(?![A-Za-z0-9])"
)


def _pc_cap(part):
    """Capitalise one word part: Mc-names and O'Names included."""
    if not part:
        return part
    if part.upper().startswith("MC") and len(part) > 4:
        return "Mc" + part[2:3].upper() + part[3:].lower()
    if len(part) > 3 and part[1] == "'":
        return part[0].upper() + "'" + part[2:3].upper() + part[3:].lower()
    return part[:1].upper() + part[1:].lower()


def _pc_word(word, first, prev, nxt, sentence):
    """Re-case one all-caps token. `first` = first word of a sentence,
    `prev`/`nxt` = neighbouring raw tokens (for state-code context),
    `sentence` = sentence case (only the first word capitalised)."""
    lead = word[:len(word) - len(word.lstrip("([{\"'"))]
    body = word[len(lead):]
    trail_n = len(body) - len(body.rstrip(")]}:;,.\"'*"))      # "CSL*": a footnote mark is not part of the word
    trail = body[len(body) - trail_n:] if trail_n else ""
    body = body[:len(body) - trail_n] if trail_n else body
    if not body:
        return word
    if "(" in body[1:]:                       # A-(VIII), WIND(PD) -> re-case each part
        head, _, rest = body.partition("(")
        if rest.upper() in ("S", "ES", "IES") and trail.startswith(")"):
            # FIREARM(S) -> Firearm(s): a plural marker, not the compass point S (Scottsdale
            # UTS-650 printed "Absolute Firearm(S) Exclusion" on Cherry Hospitality, Dec 22 2026)
            return lead + _pc_word(head, first, prev, nxt, sentence) + "(" + rest.lower() + trail
        return lead + _pc_word(head, first, prev, nxt, sentence) + "(" + _pc_word(rest, False, "", nxt, sentence) + trail
    letters = [c for c in body if c.isalpha()]
    if not letters or any(c.isdigit() for c in body):
        return word
    up = body.upper()
    low = body.lower()
    if up in _PC_SPECIAL:
        return lead + _PC_SPECIAL[up] + trail
    if len(letters) <= 2:
        state_ctx = (prev or "").endswith(",") or _PC_ZIP_RE.match(nxt or "") is not None
        if state_ctx and up in _PC_STATE_CODES:
            return word
        if low in _PC_SMALL_WORDS:
            return lead + (low.capitalize() if first else low) + trail
        if low in _PC_TWO_LETTER_WORDS and (sentence or up not in _PC_ACRONYMS):
            return lead + (low.capitalize() if (first or not sentence) else low) + trail
        if up in _PC_NAME_PARTICLES:
            return lead + low.capitalize() + trail
        return word
    if low in _PC_SMALL_WORDS:
        return lead + (low.capitalize() if first else low) + trail
    if up in _PC_ACRONYMS:
        return word
    if "&" in body or ("/" in body and len(body) <= 5):
        return word
    if sentence and not first:
        return lead + low + trail
    return lead + "-".join(_pc_cap(p) for p in body.split("-")) + trail


def _proper_case(text):
    """Re-case shouting text. Whole-string caps -> title case (≤ 8 words) or
    sentence case (longer); runs of two or more caps words inside mixed-case text
    -> title case. Mixed-case text is otherwise returned unchanged."""
    if not isinstance(text, str) or len(text) < 3:
        return text
    letters = [c for c in text if c.isalpha()]
    if len(letters) < 3:
        return text
    all_upper = not any(c.islower() for c in letters)
    all_lower = not any(c.isupper() for c in letters)
    if all_upper or all_lower:
        # shouting or whispering: re-case the whole string
        if all_lower:
            text = text.upper()
        tokens = text.split(" ")
        words = [t for t in tokens if any(ch.isalpha() for ch in t)]
        sentence = len(words) > 8
        out, seen_first, seen_alnum = [], False, False
        for i, tok in enumerate(tokens):
            if not any(ch.isalpha() for ch in tok):
                out.append(tok)
                seen_alnum = seen_alnum or any(ch.isalnum() for ch in tok)
                continue
            prev = tokens[i - 1] if i else ""
            nxt = tokens[i + 1] if i + 1 < len(tokens) else ""
            if sentence:
                # sentence case: the first word, and the word after . ! ?
                first = (not seen_first) or bool(prev.rstrip() and prev.rstrip()[-1] in ".!?")
            else:
                # title case: the first word unless a number/amount precedes it
                # ("$10,000 per Occurrence")
                first = not seen_alnum
            out.append(_pc_word(tok, first, prev, nxt, sentence))
            seen_first = True
            seen_alnum = True
        return " ".join(out)

    def _run(m):
        run = m.group(0)
        toks = run.split()
        at_start = m.start() == 0
        if len(toks) == 1:
            t = toks[0].strip("()[]:;,.")
            if len([c for c in t if c.isalpha()]) < 4 or t in _PC_ACRONYMS:
                return run
            return _pc_word(toks[0], at_start, "", "", False)
        if any(len([c for c in t if c.isalpha()]) < 3 for t in toks):
            return run                      # CG DS / SSIC OFAC style codes
        if all(t.strip("()[]:;,.") in _PC_ACRONYMS for t in toks):
            return run
        return " ".join(_pc_word(t, at_start and i == 0, "", "", False) for i, t in enumerate(toks))
    return _PC_CAPS_RUN_RE.sub(_run, text)


_PLURAL_MARK_RE = re.compile(r"(?<=[a-z])\((?:S|ES|IES)\)")
_USD_AMOUNT_RE = re.compile(r"\b(?:USD|US\$)\s?(?=\d)", re.I)
_USD_WORD_RE = re.compile(r"\bUSD\s+(?=(?:Included|Not Covered|Not Insured|Excluded|Nil)\b)", re.I)


def _tidy_text(value, key=""):
    """Rendering-ready text: "USD 11,400,000.00" reads "$11,400,000" (Lloyd's schedules,
    Oct 20 2026), drop ".00" cents from dollar amounts and re-case shouting strings.
    Code-like keys are returned untouched."""
    if not isinstance(value, str) or key in _SAN_RAW_KEYS:
        return value
    v = _USD_AMOUNT_RE.sub("$", value)
    v = _USD_WORD_RE.sub("", v)
    v = _PC_CENTS_RE.sub(r"\1", v)
    # "Firearm(S)" -> "Firearm(s)": a plural marker after a lower-case word is not a capital
    return _PLURAL_MARK_RE.sub(lambda m: m.group(0).lower(), _proper_case(v))


def _sanitize_rows(rows, promote_key):
    """Normalise a list-of-rows value: drop nulls, promote bare strings to a row dict,
    wrap a single object, and clean each row dict in place."""
    if rows is None:
        return []
    if isinstance(rows, dict):
        rows = [rows]
    if isinstance(rows, str):
        rows = [rows]
    if not isinstance(rows, list):
        return []
    out = []
    for r in rows:
        if r is None:
            continue
        if isinstance(r, dict):
            _sanitize_dict(r, coverage_root=False)
            out.append(r)
        elif isinstance(r, str):
            s = _tidy_text(r.strip(), promote_key or "")
            if not s:
                continue
            out.append({promote_key: s} if promote_key else s)
        else:
            out.append(r)
    return out


def _sanitize_dict(d, coverage_root=False):
    """Normalise one dict in place (a coverage, a row, client_info, ...)."""
    for k in list(d.keys()):
        v = d[k]
        if k in _SAN_LIST_AT_COVERAGE_ONLY and not coverage_root:
            if v is None:
                d[k] = ""
            elif isinstance(v, str):
                d[k] = _tidy_text(v, k)
            elif isinstance(v, dict):
                _sanitize_dict(v)
            elif isinstance(v, list):
                d[k] = _sanitize_rows(v, None)
            continue
        if k in _SAN_ROW_LISTS:
            d[k] = _sanitize_rows(v, _SAN_ROW_LISTS[k])
        elif k in _SAN_DICT_KEYS:
            if v is None:
                d[k] = {}
            elif isinstance(v, dict):
                _sanitize_dict(v)
        elif v is None:
            if k in _SAN_STR_KEYS:
                d[k] = ""
        elif isinstance(v, str):
            d[k] = _tidy_text(v, k)
        elif isinstance(v, dict):
            _sanitize_dict(v)
        elif isinstance(v, list):
            d[k] = [(_tidy_text(x, k) if isinstance(x, str) else x) for x in v if x is not None]
            for x in d[k]:
                if isinstance(x, dict):
                    _sanitize_dict(x)
    return d


def _sanitize_for_render(data):
    """Normalise extractor output in place so the renderers never meet a null or a
    bare string where they expect "" / [] / {} / a row dict. Returns the same dict."""
    if not isinstance(data, dict):
        return data
    ci = data.get("client_info")
    if ci is None:
        data["client_info"] = {}
    elif isinstance(ci, str):
        data["client_info"] = {"named_insured": ci.strip()}
    covs = data.get("coverages")
    if not isinstance(covs, dict):
        data["coverages"] = {}
    else:
        for key in list(covs.keys()):
            cov = covs[key]
            if cov is None:
                del covs[key]
            elif not isinstance(cov, dict):
                logger.warning(f"Dropping non-object coverage block '{key}' ({type(cov).__name__})")
                del covs[key]
            else:
                _sanitize_dict(cov, coverage_root=True)
    for k in list(data.keys()):
        if k == "coverages":
            continue
        v = data[k]
        if k in _SAN_ROW_LISTS:
            data[k] = _sanitize_rows(v, _SAN_ROW_LISTS[k])
        elif k in _SAN_DICT_KEYS:
            if v is None:
                data[k] = {}
            elif isinstance(v, dict):
                _sanitize_dict(v)
        elif v is None and k in _SAN_STR_KEYS:
            data[k] = ""
        elif isinstance(v, str):
            data[k] = _tidy_text(v, k)
    return data


# ─── Main Generator ───────────────────────────────────────────

def generate_proposal(data: dict, output_path: str) -> str:
    """
    Generate a complete branded DOCX proposal.

    Args:
        data: Structured insurance data from extraction
        output_path: Path to save the DOCX file

    Returns:
        Path to the generated DOCX file
    """
    # proposal_options.hide_carrier_names (review screen tick, Dec 22 2026): every page below
    # leaves carrier names out while this block is open; see carrier_names.py
    with carrier_names.withheld(data):
        return _build_proposal(data, output_path)


def _build_proposal(data: dict, output_path: str) -> str:
    _sanitize_for_render(data)
    logger.info(f"Generating proposal for: {data.get('client_info', {}).get('named_insured', 'Unknown')}")
    # An excess policy over the liquor liability alone is its own line, never an umbrella layer
    # (also done after extraction; this covers sessions extracted before Nov 24 2026).
    try:
        from excess_liquor import run_excess_liquor
        run_excess_liquor(data)
    except Exception as _xl_err:
        logger.warning(f"Excess liquor pass skipped: {_xl_err}")
    # A GL or auto coverage without its deductibles list gets it rebuilt from the extraction's own
    # fields (also done after extraction; this covers sessions extracted before Dec 21 2026).
    try:
        from deductible_fill import fill_missing_deductibles
        fill_missing_deductibles(data)
    except Exception as _df_err:
        logger.warning(f"Deductibles net skipped: {_df_err}")
    
    doc = Document()
    
    # Set default font
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    font.color.rgb = CLASSIC_BLUE
    
    # Set margins
    for section in doc.sections:
        section.top_margin = Inches(0.7)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
    
    # Part 1: Front Matter
    generate_cover_page(doc, data)
    generate_service_team(doc, data)
    generate_premium_summary(doc, data)
    generate_payment_options(doc, data)
    generate_subjectivities(doc, data)
    generate_named_insureds(doc, data)
    generate_information_summary(doc, data)
    generate_locations(doc, data)
    
    # Part 2: Coverage Sections (only if quoted)
    coverages = data.get("coverages", {})
    if "property" in coverages:
        generate_coverage_section(doc, data, "property", "Property Coverage")
        # HotelBound (RT Specialty) placements carry a mandatory shared-limits disclosure page
        generate_hotelbound_shared_limits(doc, data)
    if "property_alt_1" in coverages:
        generate_coverage_section(doc, data, "property_alt_1",
                                  _alt_section_title(coverages, "property_alt_1", "Property", 2))
    if "property_alt_2" in coverages:
        generate_coverage_section(doc, data, "property_alt_2",
                                  _alt_section_title(coverages, "property_alt_2", "Property", 3))
    for _pn in range(3, _PROPERTY_ALT_MAX + 1):       # 4th and 5th property quotes (HOS Management)
        _pk = f"property_alt_{_pn}"
        if _pk in coverages:
            generate_coverage_section(doc, data, _pk,
                                      _alt_section_title(coverages, _pk, "Property", _pn + 1))
    if "excess_property" in coverages:
        generate_coverage_section(doc, data, "excess_property", "Excess Property Coverage — Layer 1")
    if "excess_property_2" in coverages:
        generate_coverage_section(doc, data, "excess_property_2", "Excess Property Coverage — Layer 2")
    if "general_liability" in coverages:
        generate_coverage_section(doc, data, "general_liability", "General Liability Coverage")
    if "general_liability_alt_1" in coverages:
        generate_coverage_section(doc, data, "general_liability_alt_1",
                                  _gl_alt_section_title(coverages, "general_liability_alt_1", 2))
    if "general_liability_alt_2" in coverages:
        generate_coverage_section(doc, data, "general_liability_alt_2",
                                  _gl_alt_section_title(coverages, "general_liability_alt_2", 3))
    # Support both workers_comp and workers_compensation keys
    _wc_key = "workers_comp" if "workers_comp" in coverages else ("workers_compensation" if "workers_compensation" in coverages else None)
    if _wc_key:
        generate_coverage_section(doc, data, _wc_key, "Workers Compensation Coverage")
    if "commercial_auto" in coverages:
        generate_coverage_section(doc, data, "commercial_auto", "Commercial Auto Coverage")
    # Normalize any excess_liability / excess variants into umbrella layer slots
    _excess_aliases = ["excess_liability", "excess", "excess_layer_2", "excess_layer_3",
                       "2nd_excess", "second_excess", "3rd_excess", "third_excess"]
    for _alias in _excess_aliases:
        if _alias in coverages:
            if "umbrella" not in coverages:
                coverages["umbrella"] = coverages.pop(_alias)
            elif "umbrella_layer_2" not in coverages:
                coverages["umbrella_layer_2"] = coverages.pop(_alias)
            elif "umbrella_layer_3" not in coverages:
                coverages["umbrella_layer_3"] = coverages.pop(_alias)
            elif "umbrella_layer_4" not in coverages:
                coverages["umbrella_layer_4"] = coverages.pop(_alias)
    
    # Sort umbrella layers by attachment point before rendering
    # The extractor may assign layers in PDF order, not by actual layer structure
    _umb_keys = [k for k in ["umbrella", "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4"] if k in coverages]
    if len(_umb_keys) > 1:
        import re as _re_umb
        def _parse_attachment_point(cov_data):
            """Determine attachment point from underlying insurance or limits.
            Lower attachment = lower layer (1st excess)."""
            underlying = cov_data.get("underlying_insurance", []) if isinstance(cov_data, dict) else []
            # If underlying includes primary policies (GL, Auto, WC), it's the 1st layer
            has_primary = False
            has_umbrella_underlying = False
            max_underlying_limit = 0
            for u in underlying:
                if isinstance(u, dict):
                    cov_type = (u.get("coverage", "") or "").lower()
                    limits_str = (u.get("limits", "") or "")
                    # Parse limit amount
                    limit_nums = _re_umb.findall(r'[\$]?([\d,]+)', str(limits_str))
                    for n in limit_nums:
                        try:
                            val = int(n.replace(',', ''))
                            if val > max_underlying_limit:
                                max_underlying_limit = val
                        except ValueError:
                            pass
                    if any(kw in cov_type for kw in ["general liability", "auto", "workers", "employer"]):
                        has_primary = True
                    if any(kw in cov_type for kw in ["umbrella", "excess"]):
                        has_umbrella_underlying = True
            # If it has primary underlying, it's the 1st layer (attachment ~$1M)
            if has_primary and not has_umbrella_underlying:
                return 1000000  # $1M attachment
            # If it has umbrella/excess underlying, it's a higher layer
            # Use the max underlying limit as a proxy for attachment point
            if has_umbrella_underlying and max_underlying_limit > 0:
                return max_underlying_limit
            # Fallback: try to parse from limits description
            limits = cov_data.get("limits", []) if isinstance(cov_data, dict) else []
            for lim in limits:
                if isinstance(lim, dict):
                    desc = (lim.get("description", "") or "").lower()
                    val = (lim.get("limit", "") or "")
                    if "retention" in desc or "attachment" in desc or "underlying" in desc:
                        nums = _re_umb.findall(r'[\$]?([\d,]+)', str(val))
                        for n in nums:
                            try:
                                return int(n.replace(',', ''))
                            except ValueError:
                                pass
            # Check if underlying_insurance has any entries with $1,000,000 limits
            # This is the most reliable indicator: primary excess sits on top of $1M primary policies
            if underlying:
                for u in underlying:
                    if isinstance(u, dict):
                        limits_str = str(u.get("limits", "") or "")
                        if "1,000,000" in limits_str or "1000000" in limits_str:
                            return 1000000  # Primary excess layer
            
            # If no underlying info, use premium as proxy (higher premium = lower/primary layer usually)
            prem = cov_data.get("total_premium", 0) or cov_data.get("premium", 0) or 0
            if isinstance(cov_data, dict) and prem > 0:
                # Invert so higher premium sorts first (lower attachment point)
                return 10000000 - prem
            return 50000000  # Unknown layers sort last
        
        # Sort umbrella keys by attachment point (ascending = 1st layer first)
        _umb_sorted = sorted(_umb_keys, key=lambda k: _parse_attachment_point(coverages.get(k, {})))
        # Reassign to canonical keys: umbrella, umbrella_layer_2, umbrella_layer_3
        _canonical_keys = ["umbrella", "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4"]
        _umb_data_backup = {k: coverages[k] for k in _umb_keys}
        for i, sorted_key in enumerate(_umb_sorted):
            target_key = _canonical_keys[i]
            coverages[target_key] = _umb_data_backup[sorted_key]
        logger.info(f"Umbrella layer order after sorting: {[coverages[k].get('carrier', 'unknown') for k in _canonical_keys[:len(_umb_keys)]]}")
    
    _umb_titles = {
        "umbrella": "Umbrella / Excess Liability Coverage",
        "umbrella_layer_2": "2nd Excess Liability Layer",
        "umbrella_layer_3": "3rd Excess Liability Layer",
        "umbrella_layer_4": "4th Excess Liability Layer",
    }
    for _uk in ["umbrella", "umbrella_layer_2", "umbrella_layer_3", "umbrella_layer_4"]:
        if _uk in coverages:
            generate_coverage_section(doc, data, _uk, _umb_titles[_uk])
    if "cyber" in coverages:
        generate_coverage_section(doc, data, "cyber", "Cyber Liability Coverage")
    if "epli" in coverages:
        generate_coverage_section(doc, data, "epli", "Employment Practices Liability (EPLI) Coverage")
    if "flood" in coverages:
        generate_coverage_section(doc, data, "flood", "Flood Coverage")
    if "wind" in coverages:
        generate_coverage_section(doc, data, "wind", "Wind / Named Storm Coverage")
    if "terrorism" in coverages:
        generate_coverage_section(doc, data, "terrorism", "Terrorism / TRIA Coverage")
    if "crime" in coverages:
        generate_coverage_section(doc, data, "crime", "Crime Coverage")
    if "inland_marine" in coverages:
        generate_coverage_section(doc, data, "inland_marine", "Inland Marine Coverage")
    if "equipment_breakdown" in coverages:
        generate_coverage_section(doc, data, "equipment_breakdown", "Equipment Breakdown Coverage")
    if "liquor_liability" in coverages:
        generate_coverage_section(doc, data, "liquor_liability", "Liquor Liability Coverage")
    if "excess_liquor_liability" in coverages:
        generate_coverage_section(doc, data, "excess_liquor_liability", "Excess Liquor Liability Coverage")
    if "innkeepers_liability" in coverages:
        generate_coverage_section(doc, data, "innkeepers_liability", "Innkeepers Liability Coverage")
    if "environmental" in coverages:
        generate_coverage_section(doc, data, "environmental", "Environmental / Pollution Coverage")
    if "workplace_violence" in coverages:
        generate_coverage_section(doc, data, "workplace_violence", "Workplace Violence Coverage")
    if "garage_keepers" in coverages:
        generate_coverage_section(doc, data, "garage_keepers", "Garage Keepers Coverage")
    if "wind_deductible_buydown" in coverages:
        generate_coverage_section(doc, data, "wind_deductible_buydown", "Wind Deductible Buy Down Coverage")
    if "enviro_pack" in coverages:
        generate_coverage_section(doc, data, "enviro_pack", "Enviro Pack Coverage")
    if "earthquake" in coverages:
        generate_coverage_section(doc, data, "earthquake", "Earthquake Coverage")
    if "pollution" in coverages:
        generate_coverage_section(doc, data, "pollution", "Pollution Liability Coverage")
    if "abuse_molestation" in coverages:
        generate_coverage_section(doc, data, "abuse_molestation", "Sexual Abuse & Molestation Coverage")
    if "active_assailant" in coverages:
        generate_coverage_section(doc, data, "active_assailant", "Active Assailant Coverage")
    if "deductible_buydown" in coverages:
        generate_coverage_section(doc, data, "deductible_buydown", "Deductible Buy Down Coverage")

    # Catch-all: generate sections for any remaining _alt_ keys not explicitly handled above.
    # The heading follows the quote's Premium Summary row: the alternates that page lists by
    # number (umbrella, cyber, workers comp) keep 'Option N'; any other extra quote is named by
    # its carrier ('Liquor Liability Coverage — Mount Vernon Fire'), 'Option N' when unknown.
    for cov_key in sorted(coverages.keys()):
        if "_alt_" in cov_key and cov_key not in _PROPERTY_ALT_KEYS + (
                "general_liability_alt_1", "general_liability_alt_2"):
            base_name = cov_key.split("_alt_")[0].replace("_", " ").title()
            alt_num = cov_key.split("_alt_")[-1]
            display = f"{base_name} Coverage — Option {int(alt_num) + 1}"
            _cb, _cn = _alt_parts(cov_key)
            if _cb and _cb != "umbrella" and cov_key not in _NUMBERED_ALT_KEYS:
                display = _alt_section_title(coverages, cov_key, _pretty_line(_cb), _cn + 1)
            generate_coverage_section(doc, data, cov_key, display)
    
    # Part 3: Coverage Recommendations (before signature pages)
    generate_coverage_recommendations(doc)
    
    # Part 4: Signature Pages
    generate_confirmation_to_bind(doc, data)
    
    # Part 5: Compliance Pages (ALWAYS REQUIRED)
    generate_electronic_consent(doc)
    generate_carrier_rating(doc, data)
    generate_general_statement(doc)
    generate_property_definitions(doc)
    generate_how_we_get_paid(doc)
    generate_hub_advantage(doc)
    generate_tria_disclosure(doc)
    generate_california_licenses(doc)

    # Carrier names off the finished pages (forms lists, subjectivities, payment terms, notes)
    data.pop("carrier_names_report", None)
    if carrier_names.active():
        data["carrier_names_report"] = carrier_names.scrub_document(doc, data)

    # Save
    doc.save(output_path)
    logger.info(f"Proposal saved to: {output_path}")
    return output_path
