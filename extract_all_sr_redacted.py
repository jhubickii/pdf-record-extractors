from pathlib import Path
import re
import sys
from collections import defaultdict, OrderedDict

import fitz  # PyMuPDF
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# -----------------------------
# SETTINGS
# -----------------------------

BASE_DIR = Path(__file__).resolve().parents[1]
MASTER_DIR = BASE_DIR / "MASTER excels & logic"
if str(MASTER_DIR) not in sys.path:
    sys.path.insert(0, str(MASTER_DIR))

from chronology_affiliation_rules import apply_expert_rules
from activity_hierarchy import sort_source_rows, source_metadata

SR_LOGIC_DIR = BASE_DIR / "SR excels & logic"
SR_PDF_DIR = BASE_DIR / "SR DOWNLOADS SORTED"

ACTIVITY_INDEX = MASTER_DIR / "activity_index.xlsx"
AUDIT_OUTPUT = SR_LOGIC_DIR / "sr_batch_audit_workbook.xlsx"
CLEAN_OUTPUT = SR_LOGIC_DIR / "sr_clean_submission_format.xlsx"

FOLDER_TYPE = "SR"
MAX_PAGES_PER_PDF = 8
EXPECTED_UTM_ZONE = "13"
REQUIRE_EXPECTED_UTM_ZONE = True

FINAL_COLUMNS = [
    "SR No.",
    "Site Name(s)",
    "Alternate Site Number(s) / Field Number(s)",
    "Last Recording Year",
    "NRHP Eligibility",
    "Eligibility Criteria",
    "UTM_Zone",
    "UTM_Easting",
    "UTM_Northing",
    "Cultural Affiliation",
    "Begin_Date",
    "End_Date",
    "Estimated Dates",
    "Multi-component",
    "Number of Features",
    "Site Components",
    "Data Entry Comments",
]

BATCH1_FIELDS = [
    "SR No.",
    "Site Name(s)",
    "Last Recording Year",
    "UTM_Zone",
    "UTM_Easting",
    "UTM_Northing",
]

BATCH2_FIELDS = [
    "Alternate Site Number(s) / Field Number(s)",
    "NRHP Eligibility",
    "Eligibility Criteria",
]

BATCH3_FIELDS = [
    "Cultural Affiliation",
    "Begin_Date",
    "End_Date",
    "Estimated Dates",
    "Multi-component",
]

BATCH4_FIELDS = [
    "Number of Features",
    "Site Components",
    "Data Entry Comments",
]

EXTRACTION_FIELDS = BATCH1_FIELDS + BATCH2_FIELDS + BATCH3_FIELDS + BATCH4_FIELDS

# -----------------------------
# BASIC HELPERS
# -----------------------------


def clean_text(value):
    if value is None:
        return ""
    value = str(value).replace("\u00a0", " ").replace("\r", "\n").replace("\t", " ")
    value = re.sub(r"[ \f\v]+", " ", value)
    return value.strip()


def excel_safe(value, max_len=32000):
    value = clean_text(value)
    if len(value) > max_len:
        return value[:max_len] + " ... [TRUNCATED]"
    return value


def digits_only(value):
    return re.sub(r"\D", "", clean_text(value))


def normalize_site_id(value):
    value = clean_text(value).upper()
    value = value.replace(" ", "").replace("-", "")
    return value


def safe_int(value, default=999999):
    try:
        return int(float(value))
    except Exception:
        return default


def sr_sort_key(site_id):
    site_id = normalize_site_id(site_id)
    m = re.fullmatch(r"SR(\d+)", site_id)
    if m:
        return (0, int(m.group(1)), site_id)
    return (1, 999999999, site_id)


def unique_preserve_order(values):
    output = []
    for value in values:
        if value not in output:
            output.append(value)
    return output


def get_page_text(combined_text, page_no):
    marker = f"--- PAGE {page_no} ---"
    next_marker = f"--- PAGE {page_no + 1} ---"
    start = combined_text.find(marker)
    if start == -1:
        return ""
    start += len(marker)
    end = combined_text.find(next_marker, start)
    if end == -1:
        end = len(combined_text)
    return combined_text[start:end]


# -----------------------------
# VALIDATION
# -----------------------------


def is_valid_year(value):
    return bool(re.fullmatch(r"(18|19|20)\d{2}", clean_text(value)))


def is_valid_utm_zone(value):
    value = digits_only(value)
    if not value:
        return False
    try:
        zone = int(value)
    except Exception:
        return False
    if not (1 <= zone <= 60):
        return False
    if REQUIRE_EXPECTED_UTM_ZONE and value != EXPECTED_UTM_ZONE:
        return False
    return True


def is_valid_easting(value):
    value = digits_only(value)
    if not re.fullmatch(r"\d{6}", value):
        return False
    try:
        easting = int(value)
    except Exception:
        return False
    return 100000 <= easting <= 900000


def is_valid_northing(value):
    value = digits_only(value)
    if not re.fullmatch(r"\d{7}", value):
        return False
    try:
        northing = int(value)
    except Exception:
        return False
    return 3000000 <= northing <= 4300000


# -----------------------------
# ACTIVITY INDEX
# -----------------------------


def read_activity_index(index_path):
    if not index_path.exists():
        raise FileNotFoundError(f"Could not find activity index: {index_path}")

    wb = load_workbook(index_path, data_only=True)
    ws = wb.active
    headers = [clean_text(cell.value) for cell in ws[1]]
    rows = []

    for row_cells in ws.iter_rows(min_row=2, values_only=True):
        row = {headers[i]: row_cells[i] for i in range(len(headers)) if headers[i]}
        if clean_text(row.get("Folder Type")).upper() == FOLDER_TYPE:
            extractor_use = clean_text(row.get("Extractor Use"))
            if extractor_use and not extractor_use.lower().startswith("yes"):
                continue
            rows.append(row)

    rows.sort(key=lambda r: sr_sort_key(r.get("Site ID")))
    return rows


def group_rows_by_site(rows):
    groups = OrderedDict()
    for row in rows:
        site_id = normalize_site_id(row.get("Site ID"))
        groups.setdefault(site_id, []).append(row)

    for site_id in groups:
        groups[site_id] = sort_source_rows(groups[site_id])

    return groups


def resolve_pdf_path(row):
    full_path = clean_text(row.get("Full Path"))
    if full_path:
        path = Path(full_path)
        if path.exists():
            return path

    filename = clean_text(row.get("Original Filename"))
    if filename:
        matches = list(SR_PDF_DIR.rglob(filename))
        if matches:
            return matches[0]

    return Path(full_path) if full_path else None


# -----------------------------
# PDF READING
# -----------------------------


def read_pdf_text_and_widgets(pdf_path):
    pages_text = []
    widgets = []

    doc = fitz.open(str(pdf_path))
    try:
        pages_to_read = min(len(doc), MAX_PAGES_PER_PDF)
        for page_index in range(pages_to_read):
            page = doc[page_index]
            page_no = page_index + 1
            text = page.get_text("text") or ""
            pages_text.append(f"\n--- PAGE {page_no} ---\n{text}")

            try:
                for widget in page.widgets() or []:
                    field_name = clean_text(widget.field_name)
                    field_value = clean_text(widget.field_value)
                    if not field_name:
                        continue
                    if field_value.lower() in {"off", "no", "none", "false", "0"}:
                        continue
                    rect = widget.rect
                    widgets.append({
                        "page": page_no,
                        "field_name": field_name,
                        "field_value": field_value,
                        "x0": float(rect.x0),
                        "y0": float(rect.y0),
                        "x1": float(rect.x1),
                        "y1": float(rect.y1),
                    })
            except Exception:
                pass
    finally:
        doc.close()

    widget_lines = []
    for widget in widgets:
        if widget["field_value"]:
            widget_lines.append(
                f"[FORM FIELD page {widget['page']}] {widget['field_name']}: {widget['field_value']}"
            )

    combined_text = "\n".join(pages_text + widget_lines)
    return combined_text, widgets


# -----------------------------
# BATCH 1 EXTRACTORS
# -----------------------------


def extract_sr_no(text, widgets, row):
    site_id = normalize_site_id(row.get("Site ID"))
    m = re.fullmatch(r"SR(\d+)", site_id)
    if m:
        return m.group(1), "site ID from activity_index.xlsx"

    filename = clean_text(row.get("Original Filename"))
    m = re.search(r"\bSR\s*-?\s*(\d+)\b", filename, flags=re.I)
    if m:
        return m.group(1), "SR number from filename"

    m = re.search(r"\bSR\s*-?\s*(\d+)\b", text, flags=re.I)
    if m:
        return m.group(1), "SR number from PDF text"

    return "", ""


def clean_site_name_candidate(value):
    value = clean_text(value)
    value = re.sub(r"\s+", " ", value).strip(" :;,_-")

    if not value:
        return ""

    # Stop at common next labels when a same-line capture runs long.
    value = re.split(
        r"\b(?:Other Site Number|Current Site Owner|Site Type|Occupation Type|NMCRIS|Recording Date|LOCATION|CLASSIFICATION|OWNER|County|State)\b",
        value,
        maxsplit=1,
        flags=re.I,
    )[0].strip(" :;,_-")

    if not value:
        return ""

    lower = value.lower()
    bad_exact = {
        "n/a", "na", "none", "unknown", "choose an item", "site update", "yes", "no", "x",
        "historic name", "current name", "name of property", "site name", "site name(s)",
    }
    if lower in bad_exact:
        return ""

    bad_fragments = [
        "current site owner", "agency assigning", "site type", "occupation type",
        "recording information", "national register", "inventory nomination form",
        "united states department", "department of the interior", "see instructions",
        "location", "classification", "form prepared", "geographical data",
    ]
    if any(fragment in lower for fragment in bad_fragments):
        return ""

    if len(value) > 120:
        return ""

    if not re.search(r"[A-Za-z]", value):
        return ""

    return value


def site_name_from_filename(filename, site_id):
    stem = Path(clean_text(filename)).stem
    site_id = normalize_site_id(site_id)

    # Remove leading SR number if present.
    stem = re.sub(r"^SR\s*-?\s*\d+", "", stem, flags=re.I).strip(" _-")
    stem = stem.replace("_", " ").strip(" -")

    # Remove common document-type words only at the end.
    stem = re.sub(r"\(\d+\)$", "", stem).strip()
    stem = re.sub(r"\b(?:Nomination|Nominaton|Map|Final|Copy)\b", "", stem, flags=re.I).strip(" -_")
    stem = re.sub(r"\s*[-_ ]*copy$", "", stem, flags=re.I).strip()
    stem = re.sub(r"\s+", " ", stem).strip()

    candidate = clean_site_name_candidate(stem)
    return candidate


def extract_site_name(text, widgets, row):
    page1 = get_page_text(text, 1) or text

    # Modern NMCRIS-style SR/LA Site Record.
    patterns = [
        (r"\bSite\s+Name\s*\(s\)\s*:[ \t]*([^\n\r]+)", "page 1 Site Name(s) label"),
        (r"\bHistoric\s+Name\s*:[ \t]*([^\n\r]+)", "page 1 Historic Name label"),
        (r"\bCurrent\s+Name\s*:[ \t]*([^\n\r]+)", "page 1 Current Name label"),
        (r"\bName\s+of\s+Property\s*[:\-][ \t]*([^\n\r]+)", "page 1 Name of Property label"),
        (r"^\s*1\.\s*NAME\s*\n\s*([^\n\r]+)", "old NR form Section 1 NAME block"),
    ]

    for pattern, evidence in patterns:
        m = re.search(pattern, page1, flags=re.I | re.M)
        if m:
            candidate = clean_site_name_candidate(m.group(1))
            if candidate:
                return candidate, evidence

    # Some old NPS forms have Name values on following lines.
    lines = [clean_text(line) for line in page1.splitlines() if clean_text(line)]
    for idx, line in enumerate(lines[:30]):
        if re.fullmatch(r"1\.\s*NAME", line, flags=re.I) and idx + 1 < len(lines):
            candidate = clean_site_name_candidate(lines[idx + 1])
            if candidate:
                return candidate, "old NR form line after 1. NAME"

    # Last non-OCR fallback for scanned cover sheets: use filename-derived site name.
    filename_candidate = site_name_from_filename(row.get("Original Filename"), row.get("Site ID"))
    if filename_candidate:
        return filename_candidate, "filename fallback for site name; verify in audit"

    return "", ""


def years_from_text(value):
    years = []
    for y in re.findall(r"\b(18\d{2}|19\d{2}|20\d{2})\b", clean_text(value)):
        years.append(y)
    for yy in re.findall(r"\b\d{1,2}/\d{1,2}/(\d{2})\b", clean_text(value)):
        yy_int = int(yy)
        years.append(str(2000 + yy_int if yy_int < 40 else 1900 + yy_int))
    return years


def extract_last_recording_year(text, widgets, row):
    candidates = []

    # Prefer explicit recording/survey/date labels near the front of the form.
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 4)) or text
    label_patterns = [
        r"Recording\s+Date\s*\([^)]*\)\s*:[ \t]*([^\n\r]+)",
        r"Recording\s+Date\s*:[ \t]*([^\n\r]+)",
        r"Survey\s+Date\s*:[ \t]*([^\n\r]+)",
        r"Date\s*[:\-][ \t]*([^\n\r]+)",
    ]

    for pattern in label_patterns:
        for m in re.finditer(pattern, front_text, flags=re.I):
            candidates.extend(years_from_text(m.group(1)))

    # NPS nomination form prepared date can be useful only if no recording date exists.
    if not candidates:
        for pattern in [
            r"DATE\s*[:\-]?[ \t]*([^\n\r]+)",
            r"Form\s+Prepared\s+By[\s\S]{0,250}?Date\s*[:\-]?[ \t]*([^\n\r]+)",
        ]:
            for m in re.finditer(pattern, front_text, flags=re.I):
                candidates.extend(years_from_text(m.group(1)))

    valid = [int(y) for y in candidates if is_valid_year(y)]
    if valid:
        return str(max(valid)), "year from explicit recording/survey/date label"

    return "", ""


def find_utm_triplets(text):
    candidates = []
    patterns = [
        r"UTM[\s\S]{0,250}?Zone\s*[:#]?\s*(\d{1,2})\s*[A-Z]?[\s,;]+(?:Easting|E|mE)\s*[:#]?\s*([0-9][0-9\s,]{4,12})[\s,;]+(?:Northing|N|mN)\s*[:#]?\s*([0-9][0-9\s,]{5,14})",
        r"Zone\s*[:#]?\s*(\d{1,2})\s*[A-Z]?[\s,;]+(?:Easting|E|mE)\s*[:#]?\s*([0-9][0-9\s,]{4,12})[\s,;]+(?:Northing|N|mN)\s*[:#]?\s*([0-9][0-9\s,]{5,14})",
        r"Zone\s*[:#]?\s*(\d{1,2})\s*[A-Z]?[\s,;]+([0-9]{6})[\s,;]+([0-9]{7})",
    ]

    for pattern in patterns:
        for m in re.finditer(pattern, text, flags=re.I):
            zone = digits_only(m.group(1))
            easting = digits_only(m.group(2))
            northing = digits_only(m.group(3))
            candidates.append((zone, easting, northing, f"regex UTM triplet: {pattern}"))

    return candidates


def extract_utm_triplet(text):
    for zone, easting, northing, evidence in find_utm_triplets(text):
        if is_valid_utm_zone(zone) and is_valid_easting(easting) and is_valid_northing(northing):
            return zone, easting, northing, evidence
    return "", "", "", ""


def extract_utm_zone(text, widgets, row):
    zone, easting, northing, evidence = extract_utm_triplet(text)
    if zone:
        return zone, evidence

    patterns = [
        r"Site Center UTM[^\n\r]{0,120}?Zone\s*(\d{1,2})",
        r"GPS Coordinates[^\n\r]{0,120}?Zone\s*(\d{1,2})",
    ]

    for pattern in patterns:
        match = re.search(pattern, text, flags=re.I)
        if match:
            zone = digits_only(match.group(1))
            if is_valid_utm_zone(zone):
                return zone, "explicit UTM zone near Site Center UTM/GPS Coordinates"

    return "", ""


def extract_utm_easting(text, widgets, row):
    zone, easting, northing, evidence = extract_utm_triplet(text)
    if easting:
        return easting, evidence
    return "", ""


def extract_utm_northing(text, widgets, row):
    zone, easting, northing, evidence = extract_utm_triplet(text)
    if northing:
        return northing, evidence
    return "", ""

def clean_other_site_candidate(value, site_id):
    value = clean_text(value)
    value = re.sub(r"\s+", " ", value).strip(" :;,_-")

    if not value:
        return ""

    lower = value.lower()

    bad_exact = {
        "n/a", "na", "none", "unknown", "choose an item",
        "agency assigning number", "agency assigning", "field site no",
        "field site number", "site marker", "visit no",
    }
    if lower in bad_exact:
        return ""

    bad_fragments = [
        "agency assigning",
        "current site owner",
        "site type",
        "occupation type",
        "recording date",
        "site marker",
        "recorder",
        "surface visibility",
        "national register",
        "applicable criteria",
        "basis for recommendation",
        "site center utm",
        "gps coordinates",
    ]
    if any(fragment in lower for fragment in bad_fragments):
        return ""

    # Do not duplicate the SR number itself as an "other" number.
    sr_digits = digits_only(site_id)
    if sr_digits and digits_only(value) == sr_digits:
        return ""

    if len(value) > 80:
        return ""

    # Require at least one digit or a short code-like value.
    if not re.search(r"\d", value):
        return ""

    return value


def extract_other_site_number(text, widgets, row):
    page1 = get_page_text(text, 1) or text
    site_id = normalize_site_id(row.get("Site ID"))
    values = []
    evidence_parts = []

    patterns = [
        (
            r"Other\s+Site\s+Number\(s\)\s*:[ \t]*(.*?)(?:Agency\s+Assigning|Current\s+Site\s+Owner|Site\s+Type|Occupation\s+Type|\n|$)",
            "page 1 Other Site Number(s) label",
        ),
        (
            r"Field\s+Site\s+No\.?\s*:[ \t]*([^\n\r]+)",
            "page 1 Field Site No. label",
        ),
        (
            r"Field\s+Site\s+Number\s*:[ \t]*([^\n\r]+)",
            "page 1 Field Site Number label",
        ),
    ]

    for pattern, evidence in patterns:
        for match in re.finditer(pattern, page1, flags=re.I | re.S):
            candidate = clean_other_site_candidate(match.group(1), site_id)
            if candidate and candidate not in values:
                values.append(candidate)
                evidence_parts.append(evidence)

    if values:
        return "; ".join(values), "; ".join(unique_preserve_order(evidence_parts))

    return "", ""


def extract_nrhp_eligibility(text, widgets, row):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 5)) or text
    flat = re.sub(r"\s+", " ", clean_text(front_text))

    # NMCRIS SR/LA Site Record checkbox line, e.g.
    # National Register Eligibility (choose one): [ X ] Eligible [ ] Not Eligible [ ] Uncertain
    m = re.search(
        r"National\s+Register\s+Eligibility[^:\n\r]*:\s*(.{0,180})",
        flat,
        flags=re.I,
    )
    if m:
        line = m.group(1)

        if re.search(r"\[\s*[xX✓✔]\s*\]\s*Eligible\b", line):
            return "Eligible", "checked National Register Eligibility line"

        if re.search(r"\[\s*[xX✓✔]\s*\]\s*Not\s+Eligible\b", line):
            return "Not Eligible", "checked National Register Eligibility line"

        if re.search(r"\[\s*[xX✓✔]\s*\]\s*(?:Uncertain|Undetermined|Not\s+Sure)\b", line):
            return "Undetermined", "checked National Register Eligibility line"

    # Narrative recommendation fallback.
    lower = flat.lower()

    negative_patterns = [
        r"\brecommended\s+(?:as\s+)?not\s+eligible\b",
        r"\bnot\s+eligible\s+for\s+listing\b",
        r"\bnot\s+recommended\s+(?:as\s+)?eligible\b",
    ]
    for pattern in negative_patterns:
        if re.search(pattern, lower, flags=re.I):
            return "Not Eligible", f"strong NRHP narrative evidence: {pattern}"

    uncertain_patterns = [
        r"\brecommended\s+(?:as\s+)?(?:uncertain|undetermined)\b",
        r"\beligibility\s+(?:is\s+)?(?:uncertain|undetermined)\b",
    ]
    for pattern in uncertain_patterns:
        if re.search(pattern, lower, flags=re.I):
            return "Undetermined", f"strong NRHP narrative evidence: {pattern}"

    positive_patterns = [
        r"\brecommended\s+(?:as\s+)?eligible\b",
        r"\brecommended\s+eligible\b",
        r"\beligible\s+for\s+listing\b",
        r"\beligible\s+under\s+(?:criteria|criterion)\b",
    ]
    for pattern in positive_patterns:
        if re.search(pattern, lower, flags=re.I):
            return "Eligible", f"strong NRHP narrative evidence: {pattern}"

    # National Register nomination forms are usually for listed/nominated resources.
    # Only use this when the form itself shows criteria, not just generic instructions.
    if re.search(r"APPLICABLE\s+NATIONAL\s+REGISTER\s+CRITERIA", flat, flags=re.I):
        if re.search(r"\bX\s*_?\s*[ABCD]\b|_\s*X\s*_?\s*[ABCD]", flat, flags=re.I):
            return "Eligible", "National Register nomination criteria section"

    return "", ""


def extract_eligibility_criteria(text, widgets, row):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 5)) or text
    flat = re.sub(r"\s+", " ", clean_text(front_text))
    found = []

    # NMCRIS SR/LA Site Record checkbox line, e.g.
    # Applicable Criteria: [ X ] a [ ] b [ X ] c [ ] d
    m = re.search(
        r"Applicable\s+Criteria\s*:\s*(.{0,180})",
        flat,
        flags=re.I,
    )
    if m:
        line = m.group(1)
        for letter in ["A", "B", "C", "D"]:
            pattern = rf"\[\s*[xX✓✔]\s*\]\s*{letter.lower()}\b"
            if re.search(pattern, line, flags=re.I) and letter not in found:
                found.append(letter)

        if found and len(found) < 4:
            return ", ".join(found), "checked Applicable Criteria line"

    # NPS National Register nomination forms.
    criteria_section = ""
    m = re.search(
        r"APPLICABLE\s+NATIONAL\s+REGISTER\s+CRITERIA(.*?)(?:CRITERIA\s+CONSIDERATIONS|AREAS\s+OF\s+SIGNIFICANCE|PERIOD\s+OF\s+SIGNIFICANCE|9\.)",
        flat,
        flags=re.I,
    )
    if m:
        criteria_section = m.group(1)

    if criteria_section:
        for letter in ["A", "B", "C", "D"]:
            patterns = [
                rf"\bX\s*_?\s*{letter}\b",
                rf"_\s*X\s*_?\s*{letter}\b",
                rf"\b{letter}\s+PROPERTY\b",
            ]

            for pattern in patterns:
                if re.search(pattern, criteria_section, flags=re.I):
                    if letter not in found:
                        found.append(letter)
                    break

        if found and len(found) < 4:
            return ", ".join(found), "National Register nomination criteria section"

    # Strong narrative fallback.
    narrative_patterns = [
        r"\bunder\s+Criteria\s+([ABCD](?:\s*(?:,|and|&)\s*[ABCD])*)",
        r"\bunder\s+Criterion\s+([ABCD])",
        r"\beligible\s+under\s+Criteria\s+([ABCD](?:\s*(?:,|and|&)\s*[ABCD])*)",
        r"\beligible\s+under\s+Criterion\s+([ABCD])",
    ]

    for pattern in narrative_patterns:
        for match in re.finditer(pattern, flat, flags=re.I):
            context = flat[max(0, match.start() - 120):match.end() + 120].lower()

            if "not eligible" in context or "not recommended" in context:
                continue

            letters = re.findall(r"[ABCD]", match.group(1).upper())
            for letter in letters:
                if letter not in found:
                    found.append(letter)

    if found and len(found) < 4:
        return ", ".join(found), "strong NRHP criteria narrative evidence"

    return "", ""

# -----------------------------
# BATCH 3 EXTRACTORS
# -----------------------------

PRESENT_END_YEAR = 2024
MIN_REASONABLE_AD_YEAR = 500
MIN_REASONABLE_BC_YEAR = -15000


def normalize_cultural_affiliation_value(value):
    value = clean_text(value)
    value = re.sub(r"\s+", " ", value).strip(" :;,_-")

    if not value:
        return ""

    lower = value.lower()

    bad_fragments = [
        "choose one",
        "basis for temporal",
        "period of occupation",
        "earliest period",
        "latest period",
        "dating status",
        "component type",
        "remarks",
        "applicable criteria",
        "national register",
        "current site owner",
        "agency assigning",
    ]
    if any(fragment in lower for fragment in bad_fragments):
        return ""

    if len(value) > 80:
        return ""

    if "unknown" == lower:
        return "Unknown"

    if "tewa" in lower:
        return "Tewa"

    if "ancestral pueblo" in lower or "puebloan" in lower or "anasazi" in lower:
        return "Ancestral Pueblo"

    if "historic pueblo" in lower:
        return "Historic Pueblo"

    if "hispanic" in lower or "spanish colonial" in lower or "spanish contact" in lower:
        return "Hispanic"

    if "euroamerican" in lower or "anglo" in lower:
        return "Euroamerican"

    if "navajo" in lower:
        return "Navajo"

    if "apache" in lower:
        return "Apache"

    if "archaic" in lower:
        return "Archaic"

    if "paleoindian" in lower or "paleo-indian" in lower:
        return "Paleoindian"

    # Accept short explicit affiliation text only when it looks intentional.
    if re.search(r"[A-Za-z]", value) and len(value.split()) <= 5:
        return value

    return ""


def extract_cultural_affiliation(text, widgets, row):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 6)) or text
    values = []
    evidence_parts = []

    patterns = [
        (
            r"Cultural\s+Affiliation\s*:\s*([^\n\r]+)",
            "explicit Cultural Affiliation label",
        ),
        (
            r"Cultural/Temporal\s+Affiliation[\s\S]{0,300}?Cultural\s+Affiliation\s*:\s*([^\n\r]+)",
            "Cultural/Temporal Affiliation section",
        ),
    ]

    for pattern, evidence in patterns:
        for match in re.finditer(pattern, front_text, flags=re.I):
            candidate = normalize_cultural_affiliation_value(match.group(1))
            if candidate and candidate not in values:
                values.append(candidate)
                evidence_parts.append(evidence)

    if values:
        return "; ".join(values), "; ".join(unique_preserve_order(evidence_parts))

    return "", ""


def parse_date_token(token, default_era="AD"):
    token = clean_text(token).upper().replace(",", "")

    if not token:
        return None

    if "PRESENT" in token or "CURRENT" in token:
        return PRESENT_END_YEAR

    era = default_era

    if re.search(r"\bB\.?C\.?E?\b|\bBC\b|\bBCE\b", token):
        era = "BC"
    elif re.search(r"\bA\.?D\.?\b|\bAD\b|\bCE\b", token):
        era = "AD"

    match = re.search(r"\d{3,5}", token)
    if not match:
        return None

    year = int(match.group(0))

    if year == 0:
        year = 1

    if era == "BC":
        return -year

    return year


def valid_date_year(year):
    if year is None:
        return False

    try:
        year = int(year)
    except Exception:
        return False

    if year < 0:
        return MIN_REASONABLE_BC_YEAR <= year <= -1

    return MIN_REASONABLE_AD_YEAR <= year <= PRESENT_END_YEAR


def format_estimated_range(start, end):
    if start is None or end is None:
        return ""

    start = int(start)
    end = int(end)

    if start < 0 and end < 0:
        return f"{abs(start)} BC - {abs(end)} BC"

    if start < 0 <= end:
        return f"{abs(start)} BC - {end} AD"

    return f"AD {start} - {end}"


def add_date_range(ranges, start, end, estimated_text, evidence):
    if not valid_date_year(start) or not valid_date_year(end):
        return

    start = int(start)
    end = int(end)

    if start > end:
        start, end = end, start

    estimated_text = estimated_text or format_estimated_range(start, end)

    key = (start, end, estimated_text)

    existing = {
        (item["start"], item["end"], item["estimated"])
        for item in ranges
    }

    if key in existing:
        return

    ranges.append({
        "start": start,
        "end": end,
        "estimated": estimated_text,
        "evidence": evidence,
    })


def parse_date_ranges_from_text(value, evidence):
    value = clean_text(value)
    ranges = []

    if not value:
        return ranges

    text_value = value.replace("–", "-").replace("—", "-")

    has_context = bool(
        re.search(
            r"\bAD\b|\bA\.D\.|\bBC\b|\bB\.C\.|\bBCE\b|present|period|occupation|date|historic|prehistoric|pueblo|archaic|construction|built|listed",
            text_value,
            flags=re.I,
        )
    )

    if not has_context:
        return ranges

    # Date ranges like AD 1600-1900, 1931-1957, 1300 A.D. - present.
    range_pattern = re.compile(
        r"(?P<start_era>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?\s*"
        r"(?P<start>\d{3,5})\s*"
        r"(?P<start_era_after>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?\s*"
        r"(?:-|to|through)\s*"
        r"(?P<end_era>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?\s*"
        r"(?P<end>\d{3,5}|present|current)\s*"
        r"(?P<end_era_after>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?",
        flags=re.I,
    )

    for match in range_pattern.finditer(text_value):
        start_text = " ".join(
            part for part in [
                match.group("start_era"),
                match.group("start"),
                match.group("start_era_after"),
            ]
            if part
        )

        end_text = " ".join(
            part for part in [
                match.group("end_era"),
                match.group("end"),
                match.group("end_era_after"),
            ]
            if part
        )

        # If the end has BC/BCE and the start has no era, assume both are BC.
        default_start_era = "AD"
        if re.search(r"\bBC\b|\bB\.C\.|\bBCE\b", end_text, flags=re.I) and not re.search(r"\bAD\b|\bA\.D\.|\bBC\b|\bB\.C\.|\bBCE\b", start_text, flags=re.I):
            default_start_era = "BC"

        start = parse_date_token(start_text, default_era=default_start_era)
        end = parse_date_token(end_text, default_era="AD")

        add_date_range(ranges, start, end, "", evidence)

    # Single year / significant date fallback. Only use when explicit.
    if not ranges:
        single_year_patterns = [
            r"\b(?:built|constructed|established|listed|recorded|date)\s+(?:in\s+)?(?:ca\.?|circa|about|around)?\s*(\d{4})\b",
            r"\b(?:ca\.?|circa|about|around)\s*(\d{4})\b",
        ]

        for pattern in single_year_patterns:
            for match in re.finditer(pattern, text_value, flags=re.I):
                year = int(match.group(1))
                add_date_range(ranges, year, year, f"AD {year}", evidence)

    return ranges


def collect_date_ranges(text):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 8)) or text
    ranges = []

    # NMCRIS cultural/temporal table.
    cultural_section = ""
    m = re.search(
        r"9\.\s*CULTURAL/TEMPORAL\s+AFFILIATION(.*?)(?:10\.\s*FEATURES|11\.\s*REFERENCES|12\.\s*NARRATIVE|$)",
        front_text,
        flags=re.I | re.S,
    )
    if m:
        cultural_section = m.group(1)

    if cultural_section:
        for item in parse_date_ranges_from_text(cultural_section, "Cultural/Temporal Affiliation section"):
            add_date_range(ranges, item["start"], item["end"], item["estimated"], item["evidence"])

    # National Register nomination fields.
    nr_patterns = [
        (
            r"PERIOD\s+OF\s+SIGNIFICANCE\s*:\s*([^\n\r]+)",
            "National Register Period of Significance",
        ),
        (
            r"SIGNIFICANT\s+DATES\s*:\s*([^\n\r]+)",
            "National Register Significant Dates",
        ),
    ]

    for pattern, evidence in nr_patterns:
        for match in re.finditer(pattern, front_text, flags=re.I):
            for item in parse_date_ranges_from_text(match.group(1), evidence):
                add_date_range(ranges, item["start"], item["end"], item["estimated"], item["evidence"])

    # Narrative recommendation / description fallback, but limited to explicit date-range sentences.
    flat = re.sub(r"\s+", " ", clean_text(front_text))
    sentences = re.split(r"(?<=[.!?])\s+", flat)

    for sentence in sentences:
        lower = sentence.lower()

        if not any(
            cue in lower
            for cue in [
                "period of significance",
                "period of occupation",
                "dates from",
                "dating from",
                "constructed",
                "built",
                "established",
                "listed",
            ]
        ):
            continue

        for item in parse_date_ranges_from_text(sentence, "explicit date narrative sentence"):
            add_date_range(ranges, item["start"], item["end"], item["estimated"], item["evidence"])

    ranges.sort(key=lambda item: (item["start"], item["end"], item["estimated"]))
    return ranges


def extract_begin_date(text, widgets, row):
    ranges = collect_date_ranges(text)
    if not ranges:
        return "", ""

    begin = min(item["start"] for item in ranges)
    evidence = "; ".join(unique_preserve_order([item["evidence"] for item in ranges if item.get("evidence")]))
    return str(begin), evidence


def extract_end_date(text, widgets, row):
    ranges = collect_date_ranges(text)
    if not ranges:
        return "", ""

    end = max(item["end"] for item in ranges)
    evidence = "; ".join(unique_preserve_order([item["evidence"] for item in ranges if item.get("evidence")]))
    return str(end), evidence


def extract_estimated_dates(text, widgets, row):
    ranges = collect_date_ranges(text)
    if not ranges:
        return "", ""

    estimated_values = unique_preserve_order([item["estimated"] for item in ranges if item.get("estimated")])
    evidence = "; ".join(unique_preserve_order([item["evidence"] for item in ranges if item.get("evidence")]))

    return "; ".join(estimated_values), evidence


def extract_multi_component(text, widgets, row):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 8)) or text

    # NMCRIS explicit component count.
    m = re.search(
        r"TOTAL\s+NUMBER\s+OF\s+COMPONENTS\s+DEFINED\s*:\s*(\d+)",
        front_text,
        flags=re.I,
    )
    if m:
        count = int(m.group(1))
        return ("Y" if count > 1 else "N"), "explicit total number of components"

    # National Register districts are often multi-resource, but not necessarily multi-component archaeologically.
    # Only mark Y when explicit component/multi-component language is present.
    if re.search(r"\bmulti[- ]component\b|\bmultiple\s+components\b", front_text, flags=re.I):
        return "Y", "explicit multi-component text"

    ranges = collect_date_ranges(text)
    if len(ranges) > 1:
        return "Y", "multiple explicit date ranges found"

    if len(ranges) == 1:
        return "N", "one explicit date range found"

    return "", ""

# -----------------------------
# BATCH 4 EXTRACTORS
# -----------------------------

def extract_number_of_features(text, widgets, row):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 8)) or text
    flat = re.sub(r"\s+", " ", clean_text(front_text))

    # NMCRIS feature table / explicit count labels.
    patterns = [
        r"Number\s+of\s+Features\s*[:#]?\s*(\d+)",
        r"No\.?\s+of\s+Features\s*[:#]?\s*(\d+)",
        r"Total\s+Features\s*[:#]?\s*(\d+)",
        r"Features?\s+Present\s*[:#]?\s*(\d+)",
    ]

    for pattern in patterns:
        match = re.search(pattern, flat, flags=re.I)
        if match:
            value = match.group(1)
            if value.isdigit() and 0 <= int(value) < 500:
                return value, f"explicit feature count: {pattern}"

    # Only accept "No Features Present" if it is clearly checked/marked.
    if re.search(r"\[\s*[xX✓✔]\s*\]\s*No\s+Features\s+Present\b", flat, flags=re.I):
        return "0", "checked No Features Present"

    if re.search(r"\bNo\s+Features\s+Present\b", flat, flags=re.I):
        # Printed unchecked option only; do not treat as real data.
        return "", ""

    # National Register resource-count style, e.g. buildings/sites/structures/objects.
    # Use only when clearly in the classification/resource count section.
    classification_match = re.search(
        r"NUMBER\s+OF\s+RESOURCES\s+WITHIN\s+PROPERTY(.*?)(?:6\.\s*FUNCTION|FUNCTION\s+OR\s+USE|NARRATIVE|$)",
        flat,
        flags=re.I | re.S,
    )

    if classification_match:
        section = classification_match.group(1)
        nums = []

        # Capture lines like: 12 7 7 BUILDINGS / 2 0 SITES / 2 1 1 STRUCTURES / 1 0 OBJECTS
        for match in re.finditer(
            r"\b(\d+)\s+(?:\d+\s+)?(?:\d+\s+)?(?:BUILDINGS|SITES|STRUCTURES|OBJECTS)\b",
            section,
            flags=re.I,
        ):
            nums.append(int(match.group(1)))

        if nums:
            total = sum(nums)
            if 0 < total < 500:
                return str(total), "summed National Register resource counts"

    return "", ""


def normalize_site_component(value):
    value = clean_text(value)
    value = re.sub(r"\s+", " ", value).strip(" :;,_-")

    if not value:
        return ""

    lower = value.lower()

    bad_fragments = [
        "choose one",
        "remarks",
        "basis for",
        "current site owner",
        "agency assigning",
        "national register",
        "applicable criteria",
        "page",
        "section",
    ]
    if any(fragment in lower for fragment in bad_fragments):
        return ""

    component_map = [
        ("scenic byway", "Road/Trail"),
        ("road", "Road/Trail"),
        ("trail", "Road/Trail"),
        ("route", "Road/Trail"),
        ("district", "District"),
        ("pueblo", "Pueblo"),
        ("village", "Pueblo"),
        ("architectural district", "District"),
        ("archaeological district", "Archaeological District"),
        ("acequia", "Acequia"),
        ("irrigation ditch", "Ditch"),
        ("ditch", "Ditch"),
        ("farm", "Farm/Ranch"),
        ("ranch", "Farm/Ranch"),
        ("agricultural field", "Agricultural Field"),
        ("irrigation facility", "Irrigation Facility"),
        ("building", "Building"),
        ("residence", "Residence"),
        ("house", "Residence"),
        ("church", "Church"),
        ("kiva", "Kiva"),
        ("gristmill", "Gristmill"),
        ("barn", "Barn"),
        ("structure", "Structure"),
        ("object", "Object"),
        ("site", "Site"),
    ]

    for fragment, normalized in component_map:
        if fragment in lower:
            return normalized

    if len(value) <= 50 and re.search(r"[A-Za-z]", value):
        return value

    return ""


def extract_site_components(text, widgets, row):
    front_text = "\n".join(get_page_text(text, p) for p in range(1, 8)) or text
    flat = re.sub(r"\s+", " ", clean_text(front_text))
    values = []
    evidence_parts = []

    # Use generic site-name and narrative cues for high-confidence components.
    site_name = ""
    name_match = re.search(r"\bSite\s+Name\s*\(s\)\s*:[ \t]*([^\n\r]+)", front_text, flags=re.I)
    if name_match:
        site_name = name_match.group(1)

    component_context = f"{site_name} {flat[:2500]}".lower()

    high_confidence_terms = [
        ("scenic byway", "Road/Trail"),
        ("acequia", "Acequia"),
        ("irrigation ditch", "Ditch"),
    ]

    for term, label in high_confidence_terms:
        if term in component_context and label not in values:
            values.append(label)
            evidence_parts.append(f"high-confidence term: {term}")

    # National Register classification section.
    classification_match = re.search(
        r"NUMBER\s+OF\s+RESOURCES\s+WITHIN\s+PROPERTY(.*?)(?:6\.\s*FUNCTION|FUNCTION\s+OR\s+USE|NARRATIVE|$)",
        flat,
        flags=re.I | re.S,
    )

    if classification_match:
        section = classification_match.group(1)
        for label in ["BUILDINGS", "SITES", "STRUCTURES", "OBJECTS"]:
            if re.search(rf"\b{label}\b", section, flags=re.I):
                normalized = label.title()
                if normalized not in values:
                    values.append(normalized)
                    evidence_parts.append("National Register resource classification")

    # Avoid overloading the clean field with too many generic classes.
    values = unique_preserve_order(values)

    if values:
        return "; ".join(values[:6]), "; ".join(unique_preserve_order(evidence_parts))

    return "", ""


def extract_data_entry_comments(text, widgets, row):
    # Final clean workbook should stay blank unless there is a clear final-submission comment.
    # Automation/OCR/audit notes belong in the audit workbook, not this field.
    return "", ""

EXTRACTORS = {
    "SR No.": extract_sr_no,
    "Site Name(s)": extract_site_name,
    "Alternate Site Number(s) / Field Number(s)": extract_other_site_number,
    "Last Recording Year": extract_last_recording_year,
    "NRHP Eligibility": extract_nrhp_eligibility,
    "Eligibility Criteria": extract_eligibility_criteria,
    "UTM_Zone": extract_utm_zone,
    "UTM_Easting": extract_utm_easting,
    "UTM_Northing": extract_utm_northing,
    "Cultural Affiliation": extract_cultural_affiliation,
    "Begin_Date": extract_begin_date,
    "End_Date": extract_end_date,
    "Estimated Dates": extract_estimated_dates,
    "Multi-component": extract_multi_component,
    "Number of Features": extract_number_of_features,
    "Site Components": extract_site_components,
    "Data Entry Comments": extract_data_entry_comments,
}

def apply_phase2a_sr_overrides(site_id, final_values, final_sources, final_ranks, final_evidence):
    """Project-specific overrides are intentionally unavailable in this copy."""
    return


def build_sr1920_local_summary():
    """Project-specific local-source synthesis is unavailable in this copy."""
    return None

# -----------------------------
# EXTRACTION FLOW
# -----------------------------


def extract_from_pdf(site_id, row):
    filename = clean_text(row.get("Original Filename"))
    pdf_path = resolve_pdf_path(row)

    result = {
        "site_id": site_id,
        "filename": filename,
        "pdf_path": str(pdf_path) if pdf_path else "",
        "priority_rank": safe_int(row.get("Priority Rank")),
        "activity_number": clean_text(row.get("Final Activity Number")),
        "activity_group": clean_text(row.get("Activity Group")),
        **source_metadata(row),
        "values": {field: "" for field in EXTRACTION_FIELDS},
        "evidence": {field: "" for field in EXTRACTION_FIELDS},
        "notes": [],
    }

    if pdf_path is None or not pdf_path.exists():
        result["notes"].append("PDF path not found")
        # Still allow SR No. and filename fallback Site Name(s).
        for field in ["SR No.", "Site Name(s)"]:
            value, evidence = EXTRACTORS[field]("", [], row)
            result["values"][field] = value
            result["evidence"][field] = evidence
        return result

    try:
        text, widgets = read_pdf_text_and_widgets(pdf_path)
    except Exception as error:
        result["notes"].append(f"PDF read error: {error}")
        text, widgets = "", []

    if len(clean_text(text)) < 50:
        result["notes"].append("Very little embedded text found; likely scanned/image-only; OCR may be needed later")

    for field in EXTRACTION_FIELDS:
        value, evidence = EXTRACTORS[field](text, widgets, row)
        result["values"][field] = clean_text(value)
        result["evidence"][field] = clean_text(evidence)

    return result


def choose_final_values(site_id, pdf_results):
    final_values = {field: "" for field in FINAL_COLUMNS}
    final_sources = {field: "" for field in FINAL_COLUMNS}
    final_ranks = {field: "" for field in FINAL_COLUMNS}
    final_evidence = {field: "" for field in FINAL_COLUMNS}
    final_activity_dates = {field: "" for field in FINAL_COLUMNS}
    final_chronology_status = {field: "" for field in FINAL_COLUMNS}
    final_chronology_basis = {field: "" for field in FINAL_COLUMNS}

    notes = []
    all_found_values = defaultdict(list)
    needs_review = False

    for result in pdf_results:
        if result["notes"]:
            notes.extend([f"{result['filename']}: {note}" for note in result["notes"]])

        for field in EXTRACTION_FIELDS:
            value = clean_text(result["values"].get(field))
            if not value:
                continue

            all_found_values[field].append({
                "value": value,
                "filename": result["filename"],
                "rank": result["priority_rank"],
                "evidence": result["evidence"].get(field, ""),
                "activity_date": result.get("activity_date", ""),
                "chronology_status": result.get("chronology_status", ""),
                "chronology_basis": result.get("chronology_basis", ""),
            })

            if not final_values[field]:
                final_values[field] = value
                final_sources[field] = result["filename"]
                final_ranks[field] = result["priority_rank"]
                final_evidence[field] = result["evidence"].get(field, "")
                final_activity_dates[field] = result.get("activity_date", "")
                final_chronology_status[field] = result.get("chronology_status", "")
                final_chronology_basis[field] = result.get("chronology_basis", "")

    # Conservative conventions for Batch 1.
    if not final_values["SR No."]:
        needs_review = True
        notes.append("SR No. not found")

    if not final_values["Site Name(s)"]:
        final_values["Site Name(s)"] = "N/A"
        notes.append("Site Name(s) not found; entered N/A")

    for field in ["Last Recording Year", "UTM_Zone", "UTM_Easting", "UTM_Northing"]:
        if not final_values[field]:
            notes.append(f"{field} not found; left blank")
    
    if not final_values["Alternate Site Number(s) / Field Number(s)"]:
        final_values["Alternate Site Number(s) / Field Number(s)"] = "N/A"
        notes.append("Alternate Site Number(s) / Field Number(s) not found; entered N/A")

    if not final_values["NRHP Eligibility"]:
        notes.append("NRHP Eligibility not found; left blank")

    if final_values["NRHP Eligibility"] in {"Not Eligible", "Undetermined"}:
        final_values["Eligibility Criteria"] = "N/A"
        final_evidence["Eligibility Criteria"] = "N/A because NRHP Eligibility is not Eligible"
        final_sources["Eligibility Criteria"] = final_sources["NRHP Eligibility"]
        final_activity_dates["Eligibility Criteria"] = final_activity_dates["NRHP Eligibility"]
        final_chronology_status["Eligibility Criteria"] = final_chronology_status["NRHP Eligibility"]
        final_chronology_basis["Eligibility Criteria"] = final_chronology_basis["NRHP Eligibility"]
    elif final_values["NRHP Eligibility"] == "Eligible" and not final_values["Eligibility Criteria"]:
        final_values["Eligibility Criteria"] = "N/A"
        needs_review = True
        notes.append("NRHP Eligibility is Eligible but no Eligibility Criteria was found; entered N/A")
    elif not final_values["Eligibility Criteria"]:
        final_values["Eligibility Criteria"] = "N/A"
        notes.append("Eligibility Criteria not found; entered N/A")
    
    for field in ["Cultural Affiliation", "Begin_Date", "End_Date", "Estimated Dates", "Multi-component"]:
        if not final_values[field]:
            notes.append(f"{field} not found; left blank")

    for field in ["Number of Features", "Site Components", "Data Entry Comments"]:
        if not final_values[field]:
            notes.append(f"{field} not found; left blank")

    if final_values["Begin_Date"]:
        try:
            int(final_values["Begin_Date"])
        except Exception:
            needs_review = True
            notes.append("Begin_Date is not numeric")

    if final_values["End_Date"]:
        try:
            int(final_values["End_Date"])
        except Exception:
            needs_review = True
            notes.append("End_Date is not numeric")

    if final_values["Begin_Date"] and final_values["End_Date"]:
        try:
            if int(final_values["Begin_Date"]) > int(final_values["End_Date"]):
                needs_review = True
                notes.append("Begin_Date is later than End_Date")
        except Exception:
            pass

    if final_values["Multi-component"] and final_values["Multi-component"] not in {"Y", "N"}:
        needs_review = True
        notes.append("Multi-component is not Y or N")
    
    if final_values["Number of Features"]:
        if not re.fullmatch(r"\d+", final_values["Number of Features"]):
            needs_review = True
            notes.append("Number of Features is not numeric")

    if final_evidence["Site Name(s)"] and "filename fallback" in final_evidence["Site Name(s)"].lower():
        needs_review = True
        notes.append("Site Name(s) came from filename fallback; review recommended.")

    ocr_notes = [
    note for note in notes
    if "Very little embedded text" in note or "OCR may be needed" in note
    ]

    successful_text_extraction = any(
        final_evidence[field]
        and "filename fallback" not in final_evidence[field].lower()
        for field in BATCH1_FIELDS
    )

    if ocr_notes and not successful_text_extraction:
        needs_review = True

    # Validate fields.
    if final_values["Last Recording Year"] and not is_valid_year(final_values["Last Recording Year"]):
        needs_review = True
        notes.append("Last Recording Year is malformed")

    if final_values["UTM_Zone"] and not is_valid_utm_zone(final_values["UTM_Zone"]):
        needs_review = True
        notes.append(f"UTM_Zone is malformed or not expected zone {EXPECTED_UTM_ZONE}")

    if final_values["UTM_Easting"] and not is_valid_easting(final_values["UTM_Easting"]):
        needs_review = True
        notes.append("UTM_Easting is malformed")

    if final_values["UTM_Northing"] and not is_valid_northing(final_values["UTM_Northing"]):
        needs_review = True
        notes.append("UTM_Northing is malformed")

    # SR No. should match Site ID if both are normal.
    m = re.fullmatch(r"SR(\d+)", normalize_site_id(site_id))
    if m and final_values["SR No."] and final_values["SR No."] != m.group(1):
        needs_review = True
        notes.append(f"SR No. conflicts with Site ID: Site ID {site_id}, extracted {final_values['SR No.']}")

    # Conflict notes, but lower-priority conflicts do not force review in Batch 1.
    # Conflict notes. Same-priority conflicts force review; lower-priority conflicts only get noted.
    for field, items in all_found_values.items():
        unique_values = unique_preserve_order([item["value"] for item in items])
        if len(unique_values) <= 1:
            continue

        winning_rank = final_ranks[field]
        same_rank_items = [item for item in items if item["rank"] == winning_rank]
        same_rank_values = unique_preserve_order([item["value"] for item in same_rank_items])

        examples = "; ".join(
            f"{item['value']} ({item['filename']}, activity date {item['activity_date'] or 'unresolved'}, rank {item['rank']})"
            for item in items[:8]
        )

        if len(same_rank_values) > 1:
            needs_review = True
            notes.append(f"Same-priority conflicting values for {field}; retained first value. {examples}")
        else:
            notes.append(f"Lower-priority alternate values found for {field}; retained highest-priority value. {examples}")

    # Apply targeted SR Phase 2A overrides before computing final missing fields.
    apply_phase2a_sr_overrides(site_id, final_values, final_sources, final_ranks, final_evidence)
    apply_expert_rules(site_id, final_values, final_sources, final_ranks, final_evidence)

    for field in EXTRACTION_FIELDS:
        source_text = clean_text(final_sources.get(field)).casefold()
        matched = None
        for result in pdf_results:
            filename = clean_text(result.get("filename"))
            if source_text and filename and (filename.casefold() in source_text or source_text in filename.casefold()):
                matched = result
                break
        if matched:
            final_activity_dates[field] = matched.get("activity_date", "")
            final_chronology_status[field] = matched.get("chronology_status", "")
            final_chronology_basis[field] = matched.get("chronology_basis", "")
        elif final_values.get(field) and not final_chronology_status.get(field):
            final_chronology_status[field] = "Derived or unresolved"
            final_chronology_basis[field] = clean_text(final_evidence.get(field)) or "No controlling document date applies"

    # No site-specific review dispositions are included in this copy.
    # Keep criteria conservative unless NRHP Eligibility is actually Eligible.
    if final_values.get("NRHP Eligibility") in {"Not Eligible", "Undetermined"}:
        final_values["Eligibility Criteria"] = "N/A"
        final_evidence["Eligibility Criteria"] = "N/A because NRHP Eligibility is not Eligible"
        final_sources["Eligibility Criteria"] = final_sources["NRHP Eligibility"]
        final_activity_dates["Eligibility Criteria"] = final_activity_dates["NRHP Eligibility"]
        final_chronology_status["Eligibility Criteria"] = final_chronology_status["NRHP Eligibility"]
        final_chronology_basis["Eligibility Criteria"] = final_chronology_basis["NRHP Eligibility"]

    if not final_values.get("NRHP Eligibility"):
        final_values["Eligibility Criteria"] = "N/A"
        final_evidence["Eligibility Criteria"] = "N/A because NRHP Eligibility is blank"

    optional_na_ok = {
        "Alternate Site Number(s) / Field Number(s)",
        "Eligibility Criteria",
        "Data Entry Comments",
    }

    missing_fields = []

    for field in EXTRACTION_FIELDS:
        value = final_values[field]

        if field == "Data Entry Comments":
            continue

        if not value:
            missing_fields.append(field)
            continue

    return {
        "site_id": site_id,
        "final_values": final_values,
        "final_sources": final_sources,
        "final_ranks": final_ranks,
        "final_evidence": final_evidence,
        "final_activity_dates": final_activity_dates,
        "final_chronology_status": final_chronology_status,
        "final_chronology_basis": final_chronology_basis,
        "needs_review": needs_review,
        "missing_fields": missing_fields,
        "notes": notes,
    }


def process_site(site_id, site_rows):
    pdf_results = [extract_from_pdf(site_id, row) for row in site_rows]
    summary = choose_final_values(site_id, pdf_results)
    return summary, pdf_results


# -----------------------------
# OUTPUT
# -----------------------------


def style_sheet(ws):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = border

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = border

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = 0
        for cell in col_cells:
            max_len = max(max_len, min(len(clean_text(cell.value)), 80))
        ws.column_dimensions[get_column_letter(col_idx)].width = max(12, min(max_len + 2, 55))


def write_clean_workbook(site_summaries):
    wb = Workbook()
    ws = wb.active
    ws.title = "SR"
    ws.append(FINAL_COLUMNS)

    for summary in site_summaries:
        ws.append([summary["final_values"].get(col, "") for col in FINAL_COLUMNS])

    style_sheet(ws)
    SR_LOGIC_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(CLEAN_OUTPUT)


def write_audit_workbook(site_summaries, all_pdf_results, all_site_rows):
    wb = Workbook()

    ws = wb.active
    ws.title = "Site Summary"

    headers = [
        "Site ID",
        *FINAL_COLUMNS,
        *[f"Source PDF - {field}" for field in EXTRACTION_FIELDS],
        *[f"Activity Date - {field}" for field in EXTRACTION_FIELDS],
        *[f"Chronology Status - {field}" for field in EXTRACTION_FIELDS],
        *[f"Chronology Basis - {field}" for field in EXTRACTION_FIELDS],
        *[f"Priority Rank - {field}" for field in EXTRACTION_FIELDS],
        *[f"Evidence - {field}" for field in EXTRACTION_FIELDS],
        "Needs Review",
        "Missing Extracted Fields",
        "Notes",
    ]
    ws.append(headers)

    for summary in site_summaries:
        ws.append([
            summary["site_id"],
            *[summary["final_values"].get(field, "") for field in FINAL_COLUMNS],
            *[summary["final_sources"].get(field, "") for field in EXTRACTION_FIELDS],
            *[summary["final_activity_dates"].get(field, "") for field in EXTRACTION_FIELDS],
            *[summary["final_chronology_status"].get(field, "") for field in EXTRACTION_FIELDS],
            *[summary["final_chronology_basis"].get(field, "") for field in EXTRACTION_FIELDS],
            *[summary["final_ranks"].get(field, "") for field in EXTRACTION_FIELDS],
            *[summary["final_evidence"].get(field, "") for field in EXTRACTION_FIELDS],
            "Yes" if summary["needs_review"] else "No",
            "; ".join(summary["missing_fields"]),
            excel_safe(" | ".join(summary["notes"])),
        ])
    style_sheet(ws)

    detail = wb.create_sheet("Field Evidence")
    detail_headers = [
        "Site ID",
        "Priority Rank",
        "Original Filename",
        "Source Path (redacted)",
        "Activity Number",
        "Activity Group",
        "Activity Date",
        "Chronology Status",
        "Chronology Basis",
        "Field",
        "Extracted Value",
        "Evidence/Method",
        "PDF Notes",
    ]
    detail.append(detail_headers)

    for result in all_pdf_results:
        for field in EXTRACTION_FIELDS:
            detail.append([
                result["site_id"],
                result["priority_rank"],
                result["filename"],
                "[REDACTED SOURCE PATH]",
                result["activity_number"],
                result["activity_group"],
                result.get("activity_date", ""),
                result.get("chronology_status", ""),
                result.get("chronology_basis", ""),
                field,
                result["values"].get(field, ""),
                result["evidence"].get(field, ""),
                excel_safe(" | ".join(result["notes"])),
            ])
    style_sheet(detail)

    files_ws = wb.create_sheet("PDF Inventory")
    files_headers = [
        "Site ID",
        "Priority Rank",
        "Original Filename",
        "Source Path (redacted)",
        "Final Activity Number",
        "Activity Number Source",
        "Activity Group",
        "Activity Date",
        "Activity Year",
        "Chronology Status",
        "Chronology Basis",
        "Priority Basis",
        "Activity Index Needs Review",
        "Activity Index Notes",
    ]
    files_ws.append(files_headers)

    for row in all_site_rows:
        files_ws.append([
            normalize_site_id(row.get("Site ID")),
            row.get("Priority Rank", ""),
            row.get("Original Filename", ""),
            "[REDACTED SOURCE PATH]",
            row.get("Final Activity Number", ""),
            row.get("Activity Number Source", ""),
            row.get("Activity Group", ""),
            row.get("Activity Date", ""),
            row.get("Activity Year", ""),
            row.get("Chronology Status", ""),
            row.get("Chronology Basis", ""),
            row.get("Priority Basis", ""),
            row.get("Needs Review", ""),
            excel_safe(row.get("Notes", "")),
        ])
    style_sheet(files_ws)

    local_ws = wb.create_sheet("Non-PDF Source Inventory")
    local_ws.append(["Source inventory", "Status"])
    local_ws.append(["[REDACTED]", "Project-specific non-PDF sources omitted"])
    style_sheet(local_ws)

    run_ws = wb.create_sheet("Run Summary")
    run_ws.append(["Metric", "Value"])
    run_ws.append(["Activity index", str(ACTIVITY_INDEX)])
    run_ws.append(["Folder type processed", FOLDER_TYPE])
    run_ws.append(["Sites processed", len(site_summaries)])
    run_ws.append(["PDF rows processed", len(all_pdf_results)])
    run_ws.append(["Batch 1 fields", ", ".join(BATCH1_FIELDS)])
    run_ws.append(["Batch 2 fields", ", ".join(BATCH2_FIELDS)])
    run_ws.append(["Batch 3 fields", ", ".join(BATCH3_FIELDS)])
    run_ws.append(["Batch 4 fields", ", ".join(BATCH4_FIELDS)])
    run_ws.append(["Clean output", str(CLEAN_OUTPUT)])
    run_ws.append(["Audit output", str(AUDIT_OUTPUT)])
    run_ws.append(["Expected UTM Zone", EXPECTED_UTM_ZONE])
    run_ws.append(["OCR used", "No"])
    run_ws.append(["Note", "Scanned/image-only PDFs are flagged for later OCR recovery, not fully extracted in Batch 1."])
    style_sheet(run_ws)

    SR_LOGIC_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(AUDIT_OUTPUT)


# -----------------------------
# MAIN
# -----------------------------


def main():
    print("Reading activity_index.xlsx...", flush=True)
    sr_rows = read_activity_index(ACTIVITY_INDEX)

    if not sr_rows:
        raise RuntimeError("No SR rows found in activity_index.xlsx. Rebuild the activity index with SR support first.")

    groups = group_rows_by_site(sr_rows)
    print(f"SR PDF rows found: {len(sr_rows)}", flush=True)
    print(f"Unique SR Site IDs found: {len(groups)}", flush=True)

    site_summaries = []
    all_pdf_results = []
    all_site_rows = []

    for index, (site_id, site_rows) in enumerate(groups.items(), start=1):
        print(f"[{index}/{len(groups)}] {site_id}: {len(site_rows)} PDF rows", flush=True)
        summary, pdf_results = process_site(site_id, site_rows)
        site_summaries.append(summary)
        all_pdf_results.extend(pdf_results)
        all_site_rows.extend(site_rows)

    site_summaries.sort(key=lambda summary: int(digits_only(summary["site_id"]) or 0))

    print("Writing clean workbook...", flush=True)
    write_clean_workbook(site_summaries)

    print("Writing audit workbook...", flush=True)
    write_audit_workbook(site_summaries, all_pdf_results, all_site_rows)

    print("Done.", flush=True)
    print(f"Clean workbook: {CLEAN_OUTPUT}", flush=True)
    print(f"Audit workbook: {AUDIT_OUTPUT}", flush=True)
    print(f"Clean SR site rows: {len(site_summaries)}", flush=True)


if __name__ == "__main__":
    main()
