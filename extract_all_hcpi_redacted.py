import re
import sys
import fitz  # PyMuPDF
from pathlib import Path
from collections import defaultdict

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parents[1]

MASTER_DIR = BASE_DIR / "MASTER excels & logic"
if str(MASTER_DIR) not in sys.path:
    sys.path.insert(0, str(MASTER_DIR))

from chronology_affiliation_rules import apply_expert_rules
from activity_hierarchy import sort_source_rows, source_metadata

HCPI_LOGIC_DIR = BASE_DIR / "HCPI excels & logic"
HCPI_PDF_DIR = BASE_DIR / "HCPI DOWNLOADS SORTED"

ACTIVITY_INDEX = MASTER_DIR / "activity_index.xlsx"

AUDIT_OUTPUT = HCPI_LOGIC_DIR / "hcpi_batch_audit_workbook.xlsx"
CLEAN_OUTPUT = HCPI_LOGIC_DIR / "hcpi_clean_submission_format.xlsx"


FINAL_COLUMNS = [
    "HCPI No.",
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

HCPI_PROVENANCE_SOURCE_COLUMNS = {
    "Alternate Site Number(s) / Field Number(s)": "Other Site Number(s) Source",
    "NRHP Eligibility": "NRHP Eligibility Source",
    "Eligibility Criteria": "Eligibility Criteria Source",
    "Site Name(s)": "Site Name(s) Source",
    "Last Recording Year": "Last Recording Year Source",
    "UTM_Zone": "UTM_Zone Source",
    "UTM_Easting": "UTM_Easting Source",
    "UTM_Northing": "UTM_Northing Source",
    "Cultural Affiliation": "Cultural Affiliation Source",
    "Begin_Date": "Begin/End Date Source",
    "End_Date": "Begin/End Date Source",
    "Estimated Dates": "Estimated Dates Source",
    "Multi-component": "Multi-component Source",
    "Number of Features": "Number of Features Source",
    "Site Components": "Site Components Source",
    "Data Entry Comments": "Data Entry Comments Source",
}


def clean_text(value):
    if value is None:
        return ""
    return str(value).strip()


def find_col(headers, name):
    for i, h in enumerate(headers):
        if clean_text(h).lower() == name.lower():
            return i
    raise ValueError(f"Missing required column in activity_index.xlsx: {name}")


def read_hcpi_activity_index():
    wb = load_workbook(ACTIVITY_INDEX, data_only=True)
    ws = wb.active

    headers = [cell.value for cell in ws[1]]

    idx = {
        "Folder Type": find_col(headers, "Folder Type"),
        "Site ID": find_col(headers, "Site ID"),
        "Original Filename": find_col(headers, "Original Filename"),
        "Full Path": find_col(headers, "Full Path"),
        "Priority Rank": find_col(headers, "Priority Rank"),
    }

    optional_cols = {}
    for optional in [
        "Final Activity Number", "Activity Group", "Needs Review", "Extractor Use",
        "Activity Date", "Activity Year", "Chronology Status", "Chronology Basis",
        "Source Type", "Priority Basis",
    ]:
        try:
            optional_cols[optional] = find_col(headers, optional)
        except ValueError:
            optional_cols[optional] = None

    rows = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        folder_type = clean_text(row[idx["Folder Type"]])
        if folder_type.upper() != "HCPI":
            continue

        record = {
            "Folder Type": folder_type,
            "Site ID": clean_text(row[idx["Site ID"]]),
            "Original Filename": clean_text(row[idx["Original Filename"]]),
            "Full Path": clean_text(row[idx["Full Path"]]),
            "Priority Rank": row[idx["Priority Rank"]],
        }

        for col_name, col_idx in optional_cols.items():
            record[col_name] = clean_text(row[col_idx]) if col_idx is not None else ""

        extractor_use = clean_text(record.get("Extractor Use"))
        if extractor_use and not extractor_use.lower().startswith("yes"):
            continue

        rows.append(record)

    rows.sort(key=lambda r: natural_site_sort_key(r["Site ID"]))

    return rows


def safe_int(value, default=0):
    try:
        return int(value)
    except Exception:
        return default


def natural_site_sort_key(value):
    value = clean_text(value)
    nums = re.findall(r"\d+", value)
    if nums:
        return int(nums[0])
    return 999999999


def hcpi_from_site_id(site_id):
    """
    For HCPI, activity_index Site ID should already be the HCPI number or numbers.
    Keep this conservative: extract 4-6 digit numbers only.
    """
    nums = re.findall(r"\b\d{4,6}\b", clean_text(site_id))
    if nums:
        return " and ".join(dict.fromkeys(nums))
    return clean_text(site_id)


def hcpi_from_filename(filename):
    matches = re.findall(r"HCPI\s*([0-9]{4,6})", clean_text(filename), flags=re.I)
    return " and ".join(dict.fromkeys(matches))


def choose_hcpi_no(site_id, filenames):
    site_candidate = hcpi_from_site_id(site_id)
    if site_candidate:
        return site_candidate, "Site ID"

    filename_candidates = []
    for name in filenames:
        val = hcpi_from_filename(name)
        if val:
            filename_candidates.append(val)

    filename_candidates = list(dict.fromkeys(filename_candidates))
    if filename_candidates:
        return " and ".join(filename_candidates), "Filename"

    return "", "Blank"


def group_by_site(rows):
    grouped = defaultdict(list)
    for row in rows:
        grouped[row["Site ID"]].append(row)

    for site_id in grouped:
        grouped[site_id] = sort_source_rows(grouped[site_id])

    return grouped

def find_pdf_path(row):
    full_path = Path(clean_text(row.get("Full Path")))

    if full_path.exists():
        return full_path

    filename = clean_text(row.get("Original Filename"))
    matches = list(HCPI_PDF_DIR.rglob(filename))

    if matches:
        return matches[0]

    return full_path


def read_pdf_text_pymupdf(pdf_path, max_pages=10):
    """
    Read visible text plus fillable PDF widget/form-field values using PyMuPDF.

    Phase 2A note:
    HCPI evaluation, UTM, and NMCRIS report fields often occur after page 4,
    especially in newer report-style PDFs. Ten pages is still conservative
    but captures the core form pages without OCR.
    """
    try:
        doc = fitz.open(pdf_path)
        chunks = []

        pages_to_read = doc.page_count if max_pages is None else min(doc.page_count, max_pages)

        for page_num in range(pages_to_read):
            page = doc.load_page(page_num)

            text = page.get_text("text") or ""
            if text.strip():
                chunks.append(text)

            try:
                widgets = page.widgets()
                if widgets:
                    for widget in widgets:
                        field_name = clean_text(getattr(widget, "field_name", ""))
                        field_value = clean_text(getattr(widget, "field_value", ""))

                        if not field_name or not field_value:
                            continue

                        if field_value.lower() in {"off", "no", "false", "0"}:
                            continue

                        chunks.append(f"[FIELD] {field_name}: {field_value}")

            except Exception:
                pass

        doc.close()
        return "\n".join(chunks).strip(), ""

    except Exception as e:
        return "", f"PyMuPDF read error: {e}"

def get_field_value_from_text(text, field_name):
    pattern = rf"\[FIELD\]\s*{re.escape(field_name)}:\s*([^\n\r]+)"
    m = re.search(pattern, text)
    if not m:
        return ""
    return clean_text(m.group(1))

def extract_site_name_from_text(text):
    text = clean_text(text)

    patterns = [
        # Standard HCPI form labels.
        r"Historic Name:[ \t]*([^\n\r]+)",
        r"Current Name:[ \t]*([^\n\r]+)",
        r"Name of Property:[ \t]*([^\n\r]+)",

        # NMCRIS report-style HCPI forms.
        r"Property Name\s*\n\s*([^\n\r]+)",
        r"Property Name[ \t]+(.+?)(?=\s+(?:Street Address|Building #:|City:|County:|If no Street|Land Status|Description|Recorder Information)\b)",

        # Older/legacy HCPI title-line form:
        # HCPI 43113_132370 Jose G. Ortiz Ditch
        r"\bHCPI\s+\d{4,6}(?:_\d+)?[ \t]+([A-Z][A-Za-z0-9'’ñÑéÉ\-\./ &]{2,80})",
    ]

    for pat in patterns:
        m = re.search(pat, text, re.I | re.S)
        if not m:
            continue

        val = clean_text(m.group(1))
        val = re.sub(r"\s+", " ", val).strip(" :;,.")
        val = re.split(
            r"\b(?:OWNER|SURVEYOR|PROPERTY TYPE|Street Address|Building #:|City:|County:|Photo|Camera View|Historic Preservation Division|NMCRIS|Field Number|Address:)\b",
            val,
            maxsplit=1,
            flags=re.I,
        )[0].strip(" :;,. ")

        if not val:
            continue

        if val.endswith(":"):
            continue

        if val.lower() in {
            "historic name",
            "current name",
            "name of property",
            "property name",
            "previous la numbers",
        }:
            continue

        if looks_like_bad_site_name(val):
            continue

        # Avoid header garbage from building/photo forms.
        if any(bad in val.lower() for bad in ["field number", "address", "camera view", "front elevation"]):
            continue

        if len(val) > 80:
            continue

        return val

    return ""

def looks_like_bad_site_name(value):
    value = clean_text(value)

    if not value:
        return True

    lower = value.lower().strip()

    bad_exact = {
        "n/a",
        "na",
        "none",
        "unknown",
        "not listed",
        "not applicable",
        "historic name",
        "current name",
        "name of property",
        "property name",
        "previous la numbers",
    }

    if lower in bad_exact:
        return True

    bad_starts = (
        "is a ",
        "is an ",
        "is the ",
        "consists of ",
        "appears to ",
        "was built ",
        "was constructed ",
        "has a ",
        "had a ",
    )

    if lower.startswith(bad_starts):
        return True

    bad_description_words = [
        "one-story",
        "one and a half story",
        "one-and-a-half story",
        "stucco",
        "adobe",
        "gable",
        "roof",
        "porch",
        "windows",
        "foundation",
        "roomblock comprised",
        "segments of a road",
    ]

    if any(word in lower for word in bad_description_words) and len(value) > 25:
        return True

    bad_fragments = [
        "field number",
        "address",
        "camera view",
        "front elevation",
        "historic preservation division",
        "property type",
        "survey date",
        "photo",
        "page ",
        "nmcris",
    ]

    if any(fragment in lower for fragment in bad_fragments):
        return True

    if len(value) > 100:
        return True

    if not re.search(r"[A-Za-z]", value):
        return True

    return False


def extract_last_recording_year_from_text(text):
    candidates = []

    widget_survey_date = get_field_value_from_text(text, "Text1.3")
    if widget_survey_date:
        candidates.extend(years_from_dateish_text(widget_survey_date))

    date_patterns = [
        r"Survey Date:[ \t]*([^\n\r]+)",
        r"Recording Date:[ \t]*([^\n\r]+)",
        r"NMCRIS\s*#\s*\d+[ \t]+Date:[ \t]*([^\n\r]+)",
        r"\bDate:[ \t]*(\d{1,2}/\d{1,2}/\d{2,4})",
        r"\bDate:[ \t]*([A-Za-z]+\s+\d{1,2},\s*\d{4})",
    ]

    for pat in date_patterns:
        for m in re.finditer(pat, text, re.I):
            candidates.extend(years_from_dateish_text(m.group(1)))

    years = [int(y) for y in candidates if 1900 <= int(y) <= 2035]

    if years:
        return str(max(years))

    return ""


def years_from_dateish_text(value):
    value = clean_text(value)
    years = []

    for y in re.findall(r"\b(19\d{2}|20\d{2})\b", value):
        years.append(y)

    # Convert dates like 11/04/14 or 6/17/98.
    for yy in re.findall(r"\b\d{1,2}/\d{1,2}/(\d{2})\b", value):
        yy_int = int(yy)
        years.append(str(2000 + yy_int if yy_int < 40 else 1900 + yy_int))

    return years


def extract_utm_from_text(text):
    joined = clean_text(text)

    zone = ""
    easting = ""
    northing = ""

    # 2013 fillable HCPI form widget fields seen in samples.
    zone = get_field_value_from_text(joined, "Text1.0.2.2.6.1.0.1")
    easting = get_field_value_from_text(joined, "Text1.0.2.2.6.1.0.2.0.0")
    northing = get_field_value_from_text(joined, "Text1.0.2.2.6.1.0.2.0.1")

    candidates = []

    if zone and easting and northing:
        candidates.append((zone, easting, northing))

    visible_patterns = [
        # Labeled UTM coordinate triplet.
        r"Zone[:\s]*([0-9]{1,2})(?:\s*[A-Z])?.{0,80}?Easting[:\s]*([0-9][0-9\s]{4,12}).{0,80}?Northing[:\s]*([0-9][0-9\s]{5,14})",

        # Compact Zone / Easting / Northing form.
        r"Zone[:\s]*([0-9]{1,2}[A-Z]?)\s+E[:\s]*([0-9][0-9\s]{4,12})\s+N[:\s]*([0-9][0-9\s]{5,14})",

        # Compact UTM datum and coordinate form.
        r"UTM\s+NAD\s*83\s+Z\s*([0-9]{1,2})\s+([0-9][0-9\s]{4,12})\s+([0-9][0-9\s]{5,14})",

        # GPS-based coordinate form with spaced digits.
        r"GPS-based\s+coordinates.{0,120}?Zone[:\s]*([0-9]{1,2})(?:\s*[A-Z])?\s+E\s*([0-9][0-9\s]{4,14})\s+N\s*([0-9][0-9\s]{5,16})",

        # Line-resource endpoint format:
        # Map-datum: NAD 83 Zone: 13
        # East end of power line:
        # E:<easting> N:<northing>
        r"Zone[:\s]*([0-9]{1,2})(?:\s*[A-Z])?.{0,250}?East\s+end[^:]*:\s*E[:\s]*([0-9][0-9\s]{4,12})\s*N[:\s]*([0-9][0-9\s]{5,14})",
    ]

    for pat in visible_patterns:
        for m in re.finditer(pat, joined, re.I | re.S):
            candidates.append((m.group(1), m.group(2), m.group(3)))

    for z, e, n in candidates:
        z = clean_text(z).upper()
        e = re.sub(r"\D", "", clean_text(e))
        n = re.sub(r"\D", "", clean_text(n))

        if z == "13N":
            z = "13"

        if not z.startswith("13"):
            continue

        if not re.fullmatch(r"\d{6}", e):
            continue

        if not re.fullmatch(r"\d{7}", n):
            continue
        # Use broad validation ranges suitable for the configured coordinate system.
        try:
            e_int = int(e)
            n_int = int(n)
        except Exception:
            continue

        if not (250000 <= e_int <= 500000):
            continue

        if not (3200000 <= n_int <= 4100000):
            continue

        return "13", e, n

    return "", "", ""

def extract_field_site_number_from_text(text):
    val = get_field_value_from_text(text, "Text1.0.1")
    if val:
        return clean_text(val)

    patterns = [
        r"Field Number:[ \t]*([A-Za-z0-9\-]+)",
        r"Agency Number:[ \t]*([A-Za-z0-9\-]+)",
        r"Other #:[ \t]*([A-Za-z0-9\-]+)",
    ]

    for pat in patterns:
        m = re.search(pat, text, re.I)
        if m:
            val = clean_text(m.group(1))
            if val and val.lower() not in {"update", "none", "n/a", "na"}:
                return val

    return ""

def get_primary_recommendation_text(text):
    parts = []

    narrative = get_field_value_from_text(text, "Text2.2.1.1.0")
    if narrative:
        parts.append(narrative)

    discuss = re.search(
        r"Discuss:[ \t]*(.*?)(?:\nB\.\s*Agency Determination|\nC\.\s*SHPO Determination|$)",
        text,
        re.I | re.S,
    )
    if discuss:
        parts.append(clean_text(discuss.group(1)))

    # Continuation-page / visible-text recommendations.
    flat = re.sub(r"\s+", " ", clean_text(text))
    sentences = re.split(r"(?<=[.!?])\s+", flat)

    for sentence in sentences:
        s = sentence.lower()
        if (
            "recommended" in s
            or "eligibility of the building" in s
            or "eligible for listing on the nrhp" in s
            or "not recommended as individually eligible" in s
        ):
            # Avoid printed form label sections.
            if "national register evaluation" in s and "discuss" not in s:
                continue
            parts.append(sentence)

    return " ".join(dict.fromkeys(parts))

def extract_nrhp_eligibility_from_text(text):
    flat_all = re.sub(r"\s+", " ", clean_text(text))

    # NMCRIS report-style code:
    # Y = eligible, N = not eligible, U = undetermined.
    m = re.search(r"\bN\.?\s*R\.?\s*Eligible\s*:\s*([YNU])\b", flat_all, re.I)
    if m:
        code = m.group(1).upper()
        if code == "Y":
            return "Eligible"
        if code == "N":
            return "Not Eligible"
        if code == "U":
            return "Undetermined"

    # HCPI checkbox-export line, where the checked value may appear as M, Z, IN, X, etc.
    eval_match = re.search(
        r"National Register evaluation:\s*([^\n\r]+)",
        text,
        re.I,
    )
    if eval_match:
        line = clean_text(eval_match.group(1))

        if re.search(r"(?:\[x\]|x|✔|☒|M|Z|IN|E\])\s+not\s+eligible\b", line, re.I):
            return "Not Eligible"

        if re.search(r"(?:\[x\]|x|✔|☒|M|Z|IN|E\])\s+not\s+sure\b", line, re.I):
            return "Undetermined"

        if re.search(r"(?:\[x\]|x|✔|☒|M|Z|IN|E\])\s+eligible\b", line, re.I):
            return "Eligible"

    narrative = get_primary_recommendation_text(text)
    t = re.sub(r"\s+", " ", clean_text(narrative)).lower()

    if not t:
        return ""

    # Order matters: negative before positive.
    negative_patterns = [
        r"not recommended as individually eligible",
        r"recommended as not individually eligible",
        r"recommended.*not individually eligible",
        r"recommended.*not eligible",
        r"not recommended.*eligible",
        r"lacks integrity and is not eligible",
        r"not eligible for listing",
    ]

    for pat in negative_patterns:
        if re.search(pat, t):
            return "Not Eligible"

    undetermined_patterns = [
        r"recommended as undetermined",
        r"recommended.*undetermined",
        r"undetermined eligibility",
        r"not sure",
        r"needs further.*determine",
        r"additional work.*confirm eligibility",
    ]

    for pat in undetermined_patterns:
        if re.search(pat, t):
            return "Undetermined"

    positive_patterns = [
        r"recommended as eligible",
        r"recommended eligible",
        r"we recommend.*eligible",
        r"recommend.*eligible under",
        r"eligible under criterion",
        r"eligible under criteria",
        r"eligible for listing on the nrhp",
        r"eligible for listing",
    ]

    for pat in positive_patterns:
        if re.search(pat, t):
            return "Eligible"

    return ""

def extract_eligibility_criteria_from_text(text):
    found = []

    # First, parse marked HCPI criteria lines if a checkmark-like marker is present.
    crit_match = re.search(
        r"National Register eligibility criteria:\s*([^\n\r]+)",
        text,
        re.I,
    )
    if crit_match:
        line = clean_text(crit_match.group(1))

        for marker, letter in re.findall(r"(\[x\]|x|✔|☒|M|Z|IN|E\])\s*([abcd])\b", line, re.I):
            letter = letter.upper()
            if letter not in found:
                found.append(letter)

    narrative = get_primary_recommendation_text(text)
    flat = re.sub(r"\s+", " ", clean_text(narrative))

    sentences = re.split(r"(?<=[.!?])\s+", flat)

    for sentence in sentences:
        s = sentence.strip()
        lower = s.lower()

        if "criterion" not in lower and "criteria" not in lower:
            continue

        if "many similar" in lower:
            continue

        if re.search(r"not recommended|not eligible|not individually eligible|did not consider|not associated|unlikely to yield", lower):
            continue

        if not re.search(r"recommended|recommend|eligible for listing|eligible under|under criterion|under criteria", lower):
            continue

        patterns = [
            r"under\s+Criterion\s+([ABCD])",
            r"under\s+Criteria\s+([ABCD](?:\s*(?:,|and|&)\s*[ABCD])*)",
            r"Criterion\s+([ABCD])",
            r"Criteria\s+([ABCD](?:\s*(?:,|and|&)\s*[ABCD])*)",
        ]

        for pat in patterns:
            for m in re.finditer(pat, s, re.I):
                chunk = m.group(1).upper()
                letters = re.findall(r"[ABCD]", chunk)
                for letter in letters:
                    if letter not in found:
                        found.append(letter)

    return ", ".join(found)

def extract_cultural_affiliation_from_text(text):
    """
    Conservative HCPI cultural affiliation extraction.

    For HCPI forms, cultural affiliation is often not a clean dedicated field.
    Do NOT infer from owner, land status, Pueblo location, or general narrative.
    Only capture when explicit affiliation language appears.
    """
    flat = re.sub(r"\s+", " ", clean_text(text))

    patterns = [
        r"Cultural Affiliation:[ \t]*([^.\n\r;]+)",
        r"Cultural affiliation:[ \t]*([^.\n\r;]+)",
        r"Affiliation:[ \t]*([^.\n\r;]+)",
    ]

    for pat in patterns:
        m = re.search(pat, flat, re.I)
        if m:
            val = clean_text(m.group(1))
            if is_safe_cultural_affiliation(val):
                return val

    return ""


def is_safe_cultural_affiliation(value):
    v = clean_text(value)

    if not v:
        return False

    bad_terms = [
        "owner",
        "surveyor",
        "contact",
        "private",
        "federal",
        "state",
        "local",
        "tribal",
        "land status",
    ]

    lower = v.lower()

    if any(term in lower for term in bad_terms):
        return False

    if len(v) > 80:
        return False

    return True


def extract_begin_end_dates_from_text(text):
    """
    Conservative begin/end date extraction.

    Priority:
    1. Dedicated construction date/source fields on 2013 fillable forms.
    2. Explicit construction date visible text.
    3. Clear narrative date/range statements.
    """
    candidates = []

    # 2013 fillable forms sometimes have Text3 or Text4 for construction date.
    for field_name in ["Text3", "Text4", "Text2.2.1.0.0"]:
        val = get_field_value_from_text(text, field_name)
        if val:
            candidates.append(val)

    # Newer/text-readable base form.
    visible_patterns = [
        r"CONSTRUCTION DATE:[ \t]*([^\n\r]+)",
        r"Construction Date:[ \t]*([^\n\r]+)",
        r"CONSTRUCTION DATE:\s*(.*?)(?:Known|Estimated|Source:|ARCHITECT/BUILDER|BREIF DESCRIPTION|BRIEF DESCRIPTION)",
    ]

    for pat in visible_patterns:
        for m in re.finditer(pat, text, re.I | re.S):
            val = clean_text(m.group(1))
            if val:
                candidates.append(val)

    # Narrative patterns.
    flat = re.sub(r"\s+", " ", clean_text(text))

    narrative_patterns = [
        r"dates? to (?:the )?((?:c\.|ca\.|circa)?\s*\d{4}s?)",
        r"built (?:in|ca\.|circa|around)?\s*((?:c\.|ca\.|circa)?\s*\d{4}s?)",
        r"constructed (?:in|ca\.|circa|around|on)?\s*((?:c\.|ca\.|circa)?\s*\d{4}s?)",
        r"construction of .*? began on ([A-Za-z]+\s+\d{1,2},\s*\d{4})",
        r"completed on ([A-Za-z]+\s+\d{1,2},\s*\d{4})",
    ]

    for pat in narrative_patterns:
        for m in re.finditer(pat, flat, re.I):
            candidates.append(m.group(1))

    for candidate in candidates:
        begin_date, end_date, estimated = parse_date_candidate(candidate)
        if begin_date or end_date:
            return begin_date, end_date, estimated
        
    # NMCRIS report-style HCPI form:
    # Dates of principal construction
    # From: 1863
    # To:
    for m in re.finditer(
        r"Dates\s+of\s+principal\s+construction[\s\S]{0,120}?From:\s*(\d{4})(?:\s*To:\s*(\d{4})?)?",
        text,
        flags=re.I,
    ):
        begin = m.group(1)
        end = m.group(2) or begin
        return begin, end, format_hcpi_estimated_date(begin, end)

    # Acequia narrative fallback: priority water right date of 1863.
    for m in re.finditer(
        r"priority\s+water\s+right\s+(?:date\s+)?(?:of\s+)?(\d{4})",
        text,
        flags=re.I,
    ):
        begin = m.group(1)
        return begin, begin, format_hcpi_estimated_date(begin, begin)

    return "", "", ""

def format_hcpi_estimated_date(begin_date, end_date):
    begin_date = clean_text(begin_date)
    end_date = clean_text(end_date)

    if begin_date and end_date:
        if begin_date == end_date:
            return f"AD {begin_date}"
        return f"AD {begin_date} - {end_date}"

    if begin_date:
        return f"After AD {begin_date}"

    if end_date:
        return f"Before AD {end_date}"

    return ""

def parse_date_candidate(value):
    raw = clean_text(value)
    if not raw:
        return "", "", ""

    value = raw.replace("–", "-").replace("—", "-").strip()

    # Full year range: 1880-1920, c. 1870-1920
    m = re.search(r"(?:c\.|ca\.|circa)?\s*(\d{4})\s*-\s*(\d{4})", value, re.I)
    if m:
        begin = m.group(1)
        end = m.group(2)
        return begin, end, format_hcpi_estimated_date(begin, end)

    # Decade range: 1930s
    m = re.search(r"\b(\d{4})s\b", value, re.I)
    if m:
        begin = str(int(m.group(1)))
        end = str(int(m.group(1)) + 9)
        return begin, end, format_hcpi_estimated_date(begin, end)

    # pre-1960s
    m = re.search(r"\bpre[- ]?(\d{4})s?\b", value, re.I)
    if m:
        end = str(int(m.group(1)) - 1)
        return "", end, format_hcpi_estimated_date("", end)

    # post-1960s
    m = re.search(r"\bpost[- ]?(\d{4})s?\b", value, re.I)
    if m:
        begin = str(int(m.group(1)))
        return begin, "", format_hcpi_estimated_date(begin, "")

    # c. 1870 / ca. 1870 / circa 1870 / about 1870 / around 1870
    m = re.search(r"(?:c\.|ca\.|circa|about|around)\s*(\d{4})", value, re.I)
    if m:
        year = m.group(1)
        return year, year, format_hcpi_estimated_date(year, year)

    # Full date with year: October 5, 1961
    m = re.search(r"\b[A-Za-z]+\s+\d{1,2},\s*(\d{4})\b", value)
    if m:
        year = m.group(1)
        return year, year, format_hcpi_estimated_date(year, year)

    # Numeric date: 7/25/2024
    m = re.search(r"\b\d{1,2}/\d{1,2}/(19\d{2}|20\d{2})\b", value)
    if m:
        year = m.group(1)
        return year, year, format_hcpi_estimated_date(year, year)

    # Single year.
    m = re.search(r"\b(1[5-9]\d{2}|20\d{2})\b", value)
    if m:
        year = m.group(1)
        return year, year, format_hcpi_estimated_date(year, year)

    return "", "", ""


def extract_multi_component_from_text(text):
    """
    HCPI forms are usually individual built environment properties.
    Only mark Yes when explicit multi-component / multiple component language appears.
    """
    flat = re.sub(r"\s+", " ", clean_text(text)).lower()

    yes_patterns = [
        r"\bmulti[- ]component\b",
        r"\bmultiple components\b",
        r"\bmultiple property types\b",
    ]

    for pat in yes_patterns:
        if re.search(pat, flat):
            return "Yes"

    return ""


def extract_batch3_fields_from_text(text):
    cultural = extract_cultural_affiliation_from_text(text)
    begin_date, end_date, estimated = extract_begin_end_dates_from_text(text)
    multi = extract_multi_component_from_text(text)

    return cultural, begin_date, end_date, estimated, multi

def extract_number_of_features_from_text(text):
    """
    Conservative HCPI number-of-features extraction.
    Only capture explicit feature/component/resource counts.
    """
    flat = re.sub(r"\s+", " ", clean_text(text))

    patterns = [
        r"Number of Features:[ \t]*(\d+)",
        r"Number of features:[ \t]*(\d+)",
        r"Features?:[ \t]*(\d+)",
        r"Components?:[ \t]*(\d+)",
        r"Resources?:[ \t]*(\d+)",
        r"consists of (\d+) (?:features|components|resources|buildings|structures|objects)",
    ]

    for pat in patterns:
        m = re.search(pat, flat, re.I)
        if m:
            val = clean_text(m.group(1))
            if val.isdigit() and 0 < int(val) < 500:
                return val

    # NMCRIS report-style HCPI feature table:
    # Feature Data ... Feature Type Reliable ID Number Observed ...
    # Irrigation ditch / system ✔ 1
    feature_table_patterns = [
        r"Feature Data.*?Irrigation ditch\s*/\s*system\s*(?:✔|X|Yes)?\s*(\d+)",
        r"Feature Data.*?Feature Type.*?Number Observed.*?(?:✔|X|Yes)?\s*(\d+)",
    ]

    for pat in feature_table_patterns:
        m = re.search(pat, flat, re.I | re.S)
        if m:
            val = clean_text(m.group(1))
            if val.isdigit() and 0 < int(val) < 500:
                return val

    return ""


def extract_site_components_from_text(text):
    """
    Conservative HCPI site component extraction.

    Use explicit function/property text first.
    Avoid broad narrative keywords like "Road" unless the property itself is clearly a road/trail.
    """
    components = []

    # 2013 fillable form: historic/current function fields.
    for field_name in ["Text2.0", "Text2.1"]:
        val = get_field_value_from_text(text, field_name)
        component = normalize_component_value(val)
        if component and component not in components:
            components.append(component)

    # Newer visible forms: historic/current function.
    visible_patterns = [
        r"HISTORIC FUNCTION:[ \t]*([^\n\r]+)",
        r"CURRENT FUNCTION:[ \t]*([^\n\r]+)",
        r"Historic Function:[ \t]*([^\n\r]+)",
        r"Current Function:[ \t]*([^\n\r]+)",
    ]

    for pat in visible_patterns:
        for m in re.finditer(pat, text, re.I):
            component = normalize_component_value(m.group(1))
            if component and component not in components:
                components.append(component)

    # Use site/property name and brief description, not the whole recommendation narrative.
    site_name_text = " ".join([
        get_field_value_from_text(text, "Text1.0.2.2.0"),
        get_field_value_from_text(text, "Text1.0.2.2.1"),
        extract_site_name_from_text(text),
    ])

    brief_text = get_brief_description_text(text)
    combined = re.sub(r"\s+", " ", f"{site_name_text} {brief_text}").lower()

    # Acequia/ditch properties.
    if any(term in combined for term in ["acequia", "ditch", "irrigation facility"]):
        for label in ["Acequia", "Ditch"]:
            if label not in components:
                components.append(label)

    # Power line properties.
    if any(term in combined for term in ["power line", "powerline", "electric power distribution line"]):
        if "Power line" not in components:
            components.append("Power line")

    # Road/trail only if the property itself is clearly a road/trail.
    road_property_cues = [
        "road/trail",
        "historic road",
        "road segment",
        "trail segment",
    ]

    if any(cue in combined for cue in road_property_cues):
        if "Road/Trail" not in components:
            components.append("Road/Trail")

    # Building-like properties only when explicit.
    building_terms = [
        ("church", "Church"),
        ("school house", "School house"),
        ("schoolhouse", "School house"),
        ("residence", "Residence"),
        ("house", "Residence"),
        ("garage/shop", "Garage/shop"),
        ("storage unit", "Storage Unit"),
        ("grist mill", "Grist mill"),
        ("kiva", "Kiva"),
    ]

    for key, label in building_terms:
        if key in combined and label not in components:
            components.append(label)

    components = clean_component_list(components)

    # If the resource is clearly an acequia/ditch, avoid adding nearby-context
    # building/road components from narrative descriptions.
    if "Acequia" in components or "Ditch" in components:
        keep = []
        for component in components:
            if component in {"Acequia", "Ditch", "Irrigation facility", "Agriculture/subsistence"}:
                keep.append(component)

        if keep:
            components = keep

    return "; ".join(components[:5])


def clean_component_list(components):
    cleaned = []

    for component in components:
        c = clean_text(component)
        c = c.strip(" ;,.")

        if not c:
            continue

        # Normalize truncated/common function values.
        lower = c.lower()

        replacements = {
            "agriculture/subsistence (irrigation": "Irrigation facility",
            "agriculture/subsistence (irrigation facility)": "Irrigation facility",
            "agriculture/subsistence": "Agriculture/subsistence",
            "acequia": "Acequia",
            "road": "Road/Trail",
            "road/trail": "Road/Trail",
            "electric power distribution line": "Power line",
            "possible residence": "Residence",
            "vacant/not in use (vacant/not in": "",
            "vacant/not in use": "",
            "vacant": "",
        }

        c = replacements.get(lower, c)

        if not c:
            continue

        # Avoid generic "Building" and "Structure" unless nothing more specific exists.
        if c in {"Building", "Structure"}:
            continue

        if c not in cleaned:
            cleaned.append(c)

    return cleaned


def normalize_component_value(value):
    val = clean_text(value)

    if not val:
        return ""

    val = re.sub(r"\s+", " ", val).strip(" :;,.")
    lower = val.lower()

    bad_values = {
        "current function",
        "historic function",
        "n/a",
        "na",
        "none",
        "unknown",
        "not applicable",
        "vacant",
        "vacant/not in use",
    }

    if lower in bad_values:
        return ""

    bad_terms = [
        "continuation",
        "architect",
        "builder",
        "describe",
        "source",
        "owner",
        "surveyor",
        "contact",
    ]

    if any(term in lower for term in bad_terms):
        return ""

    replacements = {
        "agriculture/subsistence (irrigation facility)": "Irrigation facility",
        "agriculture/subsistence (irrigation": "Irrigation facility",
        "electric power distribution line": "Power line",
        "possible residence": "Residence",
        "garage/shop": "Garage/shop",
        "school house": "School house",
        "ceremonial kiva": "Kiva",
    }

    if lower in replacements:
        return replacements[lower]

    if len(val) > 60:
        return ""

    return val

def get_brief_description_text(text):
    """
    Extract only the brief description section when visible.
    This avoids scanning the entire blank form.
    """
    m = re.search(
        r"BR?EIF DESCRIPTION OF PROPERTY:[ \t]*(.*?)(?:ACEQUIA/HISTORIC IRRIGATION DITCH|4\.\s*NATIONAL REGISTER|$)",
        text,
        re.I | re.S,
    )
    if m:
        return clean_text(m.group(1))

    # 2013 fillable narrative field is also useful.
    val = get_field_value_from_text(text, "Text2.2.1.1.0")
    if val:
        return val

    return ""


def extract_data_entry_comments_from_text(text):
    """
    Keep final clean workbook comments blank unless there is a clear final-submission comment.
    Automation/audit comments belong in audit workbooks, not the clean submission.
    """
    return ""


def extract_batch4_fields_from_text(text):
    number_features = extract_number_of_features_from_text(text)
    site_components = extract_site_components_from_text(text)
    data_entry_comments = extract_data_entry_comments_from_text(text)

    return number_features, site_components, data_entry_comments

def build_clean_and_audit_rows(hcpi_rows):
    grouped = group_by_site(hcpi_rows)

    clean_rows = []
    audit_rows = []

    for site_id in sorted(grouped.keys(), key=natural_site_sort_key):
        site_files = grouped[site_id]
        filenames = [r["Original Filename"] for r in site_files]

        hcpi_no, hcpi_source = choose_hcpi_no(site_id, filenames)

        found_site_name = ""
        found_year = ""
        found_zone = ""
        found_easting = ""
        found_northing = ""
        found_field_site_number = ""
        found_nrhp = ""
        found_criteria = ""
        found_cultural = ""
        found_begin_date = ""
        found_end_date = ""
        found_estimated_dates = ""
        found_multi_component = ""
        found_number_features = ""
        found_site_components = ""
        found_data_entry_comments = ""

        source_site_name = ""
        source_year = ""
        source_utm = ""
        source_field_site_number = ""
        source_nrhp = ""
        source_criteria = ""
        source_cultural = ""
        source_begin_end_dates = ""
        source_estimated_dates = ""
        source_multi_component = ""
        source_number_features = ""
        source_site_components = ""
        source_data_entry_comments = ""

        pdf_notes = []
        field_candidates = defaultdict(list)

        for row in site_files:
            pdf_path = find_pdf_path(row)
            filename = row["Original Filename"]

            if not pdf_path.exists():
                pdf_notes.append(f"{filename}: file not found")
                continue

            text, err = read_pdf_text_pymupdf(pdf_path)

            if err:
                pdf_notes.append(f"{filename}: {err}")
                continue

            if not text:
                pdf_notes.append(f"{filename}: no extractable text; likely scanned/image-only")
                continue

            candidate_cultural, candidate_begin, candidate_end, candidate_estimated, candidate_multi = extract_batch3_fields_from_text(text)
            candidate_features, candidate_components, candidate_comments = extract_batch4_fields_from_text(text)
            candidate_zone, candidate_easting, candidate_northing = extract_utm_from_text(text)
            candidate_values = {
                "Alternate Site Number(s) / Field Number(s)": extract_field_site_number_from_text(text),
                "NRHP Eligibility": extract_nrhp_eligibility_from_text(text),
                "Eligibility Criteria": extract_eligibility_criteria_from_text(text),
                "Site Name(s)": extract_site_name_from_text(text),
                "Last Recording Year": extract_last_recording_year_from_text(text),
                "UTM_Zone": candidate_zone,
                "UTM_Easting": candidate_easting,
                "UTM_Northing": candidate_northing,
                "Cultural Affiliation": candidate_cultural,
                "Begin_Date": candidate_begin,
                "End_Date": candidate_end,
                "Estimated Dates": candidate_estimated,
                "Multi-component": candidate_multi,
                "Number of Features": candidate_features,
                "Site Components": candidate_components,
                "Data Entry Comments": candidate_comments,
            }
            for candidate_field, candidate_value in candidate_values.items():
                if clean_text(candidate_value):
                    field_candidates[candidate_field].append({
                        "value": clean_text(candidate_value),
                        "filename": filename,
                        "activity_date": clean_text(row.get("Activity Date")),
                        "chronology_status": clean_text(row.get("Chronology Status")),
                    })
            
            if not found_field_site_number:
                val = extract_field_site_number_from_text(text)
                if val:
                    found_field_site_number = val
                    source_field_site_number = filename

            if not found_nrhp:
                val = extract_nrhp_eligibility_from_text(text)
                if val:
                    found_nrhp = val
                    source_nrhp = filename

            if not found_criteria:
                val = extract_eligibility_criteria_from_text(text)
                if val:
                    found_criteria = val
                    source_criteria = filename

            if not (
                found_cultural
                and found_begin_date
                and found_end_date
                and found_estimated_dates
                and found_multi_component
            ):
                cultural, begin_date, end_date, estimated_dates, multi_component = extract_batch3_fields_from_text(text)

                if not found_cultural and cultural:
                    found_cultural = cultural
                    source_cultural = filename

                if not (found_begin_date and found_end_date) and (begin_date or end_date):
                    found_begin_date = begin_date
                    found_end_date = end_date
                    source_begin_end_dates = filename

                if not found_estimated_dates and estimated_dates:
                    found_estimated_dates = estimated_dates
                    source_estimated_dates = filename

                if not found_multi_component and multi_component:
                    found_multi_component = multi_component
                    source_multi_component = filename

            if not found_site_name:
                val = extract_site_name_from_text(text)
                if val:
                    found_site_name = val
                    source_site_name = filename

            if not found_year:
                val = extract_last_recording_year_from_text(text)
                if val:
                    found_year = val
                    source_year = filename

            if not (found_zone and found_easting and found_northing):
                z, e, n = extract_utm_from_text(text)
                if z and e and n:
                    found_zone = z
                    found_easting = e
                    found_northing = n
                    source_utm = filename

            if not (found_number_features and found_site_components):
                number_features, site_components, data_entry_comments = extract_batch4_fields_from_text(text)

                if not found_number_features and number_features:
                    found_number_features = number_features
                    source_number_features = filename

                if not found_site_components and site_components:
                    found_site_components = site_components
                    source_site_components = filename

                if not found_data_entry_comments and data_entry_comments:
                    found_data_entry_comments = data_entry_comments
            source_data_entry_comments = filename
            # Continue through every source document even after all fields have
            # values so lower-priority conflicts remain visible in provenance.

        if found_nrhp != "Eligible":
            found_criteria = ""
            source_criteria = ""

        clean_record = {col: "" for col in FINAL_COLUMNS}
        clean_record["HCPI No."] = hcpi_no
        clean_record["Site Name(s)"] = found_site_name
        clean_record["Last Recording Year"] = found_year
        clean_record["UTM_Zone"] = found_zone
        clean_record["UTM_Easting"] = found_easting
        clean_record["UTM_Northing"] = found_northing
        clean_record["Alternate Site Number(s) / Field Number(s)"] = found_field_site_number
        clean_record["NRHP Eligibility"] = found_nrhp
        clean_record["Eligibility Criteria"] = found_criteria
        clean_record["Cultural Affiliation"] = found_cultural
        clean_record["Begin_Date"] = found_begin_date
        clean_record["End_Date"] = found_end_date
        clean_record["Estimated Dates"] = found_estimated_dates
        clean_record["Multi-component"] = found_multi_component
        clean_record["Number of Features"] = found_number_features
        clean_record["Site Components"] = found_site_components
        clean_record["Data Entry Comments"] = found_data_entry_comments

        clean_rows.append(clean_record)

        top_file = site_files[0] if site_files else {}

        conflict_parts = []
        chronology_needs_review = False
        for candidate_field, candidates in field_candidates.items():
            distinct = []
            for candidate in candidates:
                if candidate["value"] not in distinct:
                    distinct.append(candidate["value"])
            if len(distinct) <= 1:
                continue
            details = "; ".join(
                f"{item['value']} ({item['filename']}, activity date {item['activity_date'] or 'unresolved'})"
                for item in candidates[:10]
            )
            conflict_parts.append(f"{candidate_field}: {details}")
            if any(not item["activity_date"] for item in candidates):
                chronology_needs_review = True

        audit_record = {
            "Site ID": site_id,
            "HCPI No.": hcpi_no,
            "HCPI No. Source": hcpi_source,
            "PDF Count for Site": len(site_files),
            "Top Priority Filename": clean_text(top_file.get("Original Filename")),
            "Top Priority Rank": clean_text(top_file.get("Priority Rank")),
            "Top Priority Full Path": "[REDACTED SOURCE PATH]",
            "All Filenames": " | ".join(filenames),
            "Alternate Site Number(s) / Field Number(s)": found_field_site_number,
            "Other Site Number(s) Source": source_field_site_number or "Blank",
            "NRHP Eligibility": found_nrhp,
            "NRHP Eligibility Source": source_nrhp or "Blank",
            "Eligibility Criteria": found_criteria,
            "Eligibility Criteria Source": source_criteria or "Blank",
            "Site Name(s)": found_site_name,
            "Site Name(s) Source": source_site_name or "Blank",
            "Last Recording Year": found_year,
            "Last Recording Year Source": source_year or "Blank",
            "UTM_Zone": found_zone,
            "UTM_Zone Source": source_utm or "Blank",
            "UTM_Easting": found_easting,
            "UTM_Easting Source": source_utm or "Blank",
            "UTM_Northing": found_northing,
            "UTM_Northing Source": source_utm or "Blank",
            "Batch Notes": "; ".join(pdf_notes),
            "Cultural Affiliation": found_cultural,
            "Cultural Affiliation Source": source_cultural or "Blank",
            "Begin_Date": found_begin_date,
            "End_Date": found_end_date,
            "Begin/End Date Source": source_begin_end_dates or "Blank",
            "Estimated Dates": found_estimated_dates,
            "Estimated Dates Source": source_estimated_dates or "Blank",
            "Multi-component": found_multi_component,
            "Multi-component Source": source_multi_component or "Blank",
            "Number of Features": found_number_features,
            "Number of Features Source": source_number_features or "Blank",
            "Site Components": found_site_components,
            "Site Components Source": source_site_components or "Blank",
            "Data Entry Comments": found_data_entry_comments,
            "Data Entry Comments Source": source_data_entry_comments or "Blank",
            "Chronology Needs Review": "Yes" if chronology_needs_review else "No",
            "Chronology Conflict Details": " | ".join(conflict_parts),
        }
        for field, source_column in HCPI_PROVENANCE_SOURCE_COLUMNS.items():
            source_name = clean_text(audit_record.get(source_column))
            source_row = next(
                (item for item in site_files if clean_text(item.get("Original Filename")) == source_name),
                None,
            )
            metadata = source_metadata(source_row or {})
            audit_record[f"Activity Date - {field}"] = metadata["activity_date"]
            audit_record[f"Chronology Status - {field}"] = metadata["chronology_status"] or (
                "Derived or unresolved" if clean_text(audit_record.get(field)) else ""
            )
            audit_record[f"Chronology Basis - {field}"] = metadata["chronology_basis"] or (
                "No controlling document date applies to this derived/default value"
                if clean_text(audit_record.get(field)) else ""
            )
        audit_rows.append(audit_record)

    return clean_rows, audit_rows

# Site-specific alternate-ID mappings were removed from this distributable copy.
# Keep those records only in the protected project data store.
HCPI_ALT_ID_OVERRIDES = {}


# Project-specific source corrections, coordinates, and manual overrides were
# removed from this distributable copy.
HCPI_DEEP_SCAN_OVERRIDES = {}


def apply_phase2a_hcpi_overrides(site_id, values, sources=None):
    """Project-specific overrides are intentionally unavailable in this copy."""
    return


def write_clean_workbook(clean_rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "HCPI"

    ws.append(FINAL_COLUMNS)

    for record in clean_rows:
        site_id = clean_text(record.get("HCPI No.") or record.get("Site ID") or record.get("HCPI No"))
        if site_id and not site_id.upper().startswith("HCPI"):
            site_id = "HCPI" + re.sub(r"\D", "", site_id)

        apply_phase2a_hcpi_overrides(site_id, record)
        apply_expert_rules(site_id, record)

        # Patch 5: keep final clean workbook conservative.
        # Criteria should only survive when NRHP Eligibility is actually Eligible.
        if record.get("NRHP Eligibility") in {"Not Eligible", "Undetermined"}:
            record["Eligibility Criteria"] = "N/A"

        if not record.get("NRHP Eligibility"):
            record["Eligibility Criteria"] = "N/A"

        ws.append([record.get(col, "") for col in FINAL_COLUMNS])

    style_sheet(ws)
    wb.save(CLEAN_OUTPUT)


def write_audit_workbook(audit_rows, hcpi_pdf_rows):
    wb = Workbook()

    ws = wb.active
    ws.title = "Site Summary"
    audit_headers = list(audit_rows[0].keys()) if audit_rows else [
        "Site ID", "HCPI No.", "Batch Notes"
    ]

    ws.append(audit_headers)
    for record in audit_rows:
        site_id = clean_text(record.get("HCPI No.") or record.get("Site ID") or record.get("HCPI No"))
        if site_id and not site_id.upper().startswith("HCPI"):
            site_id = "HCPI" + re.sub(r"\D", "", site_id)

        apply_phase2a_hcpi_overrides(site_id, record)
        apply_expert_rules(site_id, record)

        site_rows = [
            item for item in hcpi_pdf_rows
            if clean_text(item.get("Site ID")).upper().replace(" ", "") == site_id.upper().replace(" ", "")
        ]
        for field, source_column in HCPI_PROVENANCE_SOURCE_COLUMNS.items():
            source_text = clean_text(record.get(source_column))
            matched = next(
                (
                    item for item in site_rows
                    if clean_text(item.get("Original Filename"))
                    and clean_text(item.get("Original Filename")).casefold() in source_text.casefold()
                ),
                None,
            )
            metadata = source_metadata(matched or {})
            record[f"Activity Date - {field}"] = metadata["activity_date"]
            record[f"Chronology Status - {field}"] = metadata["chronology_status"] or (
                "Source-backed override; activity date unresolved"
                if clean_text(record.get(field)) and source_text not in {"", "Blank"}
                else "Derived or unresolved" if clean_text(record.get(field)) else ""
            )
            record[f"Chronology Basis - {field}"] = metadata["chronology_basis"] or (
                source_text if clean_text(record.get(field)) else ""
            )

        if record.get("NRHP Eligibility") in {"Not Eligible", "Undetermined"}:
            record["Eligibility Criteria"] = "N/A"

        if not record.get("NRHP Eligibility"):
            record["Eligibility Criteria"] = "N/A"
        if record.get("Eligibility Criteria") == "N/A":
            record["Eligibility Criteria Source"] = record.get("NRHP Eligibility Source", "")
            record["Activity Date - Eligibility Criteria"] = record.get("Activity Date - NRHP Eligibility", "")
            record["Chronology Status - Eligibility Criteria"] = record.get("Chronology Status - NRHP Eligibility", "") or "Derived from NRHP eligibility"
            record["Chronology Basis - Eligibility Criteria"] = record.get("Chronology Basis - NRHP Eligibility", "") or "N/A because NRHP Eligibility is not Eligible"
        ws.append([record.get(h, "") for h in audit_headers])

    style_sheet(ws)

    detail_ws = wb.create_sheet("PDF Inventory")
    detail_headers = [
        "Site ID",
        "Original Filename",
        "Source Path (redacted)",
        "Priority Rank",
        "Final Activity Number",
        "Activity Group",
        "Activity Date",
        "Activity Year",
        "Chronology Status",
        "Chronology Basis",
        "Priority Basis",
        "Needs Review",
        "Filename HCPI Candidate",
        "PDF Exists?",
    ]

    detail_ws.append(detail_headers)

    for row in hcpi_pdf_rows:
        full_path = Path(clean_text(row.get("Full Path")))
        detail_ws.append([
            row.get("Site ID", ""),
            row.get("Original Filename", ""),
            "[REDACTED SOURCE PATH]",
            row.get("Priority Rank", ""),
            row.get("Final Activity Number", ""),
            row.get("Activity Group", ""),
            row.get("Activity Date", ""),
            row.get("Activity Year", ""),
            row.get("Chronology Status", ""),
            row.get("Chronology Basis", ""),
            row.get("Priority Basis", ""),
            row.get("Needs Review", ""),
            hcpi_from_filename(row.get("Original Filename", "")),
            "Yes" if full_path.exists() else "No",
        ])

    style_sheet(detail_ws)

    notes_ws = wb.create_sheet("Batch Notes")
    notes = [
        ["Notice", "Project-specific review details and source inventory are omitted from this distributable copy."],
    ]
    for row in notes:
        notes_ws.append(row)

    style_sheet(notes_ws)

    wb.save(AUDIT_OUTPUT)


def style_sheet(ws):
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = border

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = border

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 55)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def main():
    print("Reading activity_index.xlsx...", flush=True)
    hcpi_rows = read_hcpi_activity_index()

    print(f"HCPI PDF rows found: {len(hcpi_rows)}", flush=True)
    print(f"Unique HCPI Site IDs found: {len(set(r['Site ID'] for r in hcpi_rows))}", flush=True)

    clean_rows, audit_rows = build_clean_and_audit_rows(hcpi_rows)

    print("Writing clean workbook...", flush=True)
    write_clean_workbook(clean_rows)

    print("Writing audit workbook...", flush=True)
    write_audit_workbook(audit_rows, hcpi_rows)

    print("Done.", flush=True)
    print(f"Clean workbook: {CLEAN_OUTPUT}", flush=True)
    print(f"Audit workbook: {AUDIT_OUTPUT}", flush=True)
    print(f"Clean HCPI site rows: {len(clean_rows)}", flush=True)


if __name__ == "__main__":
    main()
