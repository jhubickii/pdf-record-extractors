from pathlib import Path
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from collections import defaultdict, OrderedDict

import fitz  # PyMuPDF
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Project-specific override modules are intentionally not imported by this
# distributable copy.  Keep those data modules in the protected project store.
def apply_la_alt_id_override(*args, **kwargs):
    return

CONCORDANCE_CANONICAL_SHA256 = None
LEGACY_LA_COORDINATE_CONCORDANCE = {}
LA_REMAINING_DEEP_SCAN_OVERRIDES = {}


# -----------------------------
# SETTINGS
# -----------------------------

# Save this script as extract_all_la_fixed.py in the same folder as activity_index.xlsx.
BASE_DIR = Path(__file__).resolve().parent
MASTER_LOGIC_DIR = BASE_DIR.parent / "MASTER excels & logic"
if str(MASTER_LOGIC_DIR) not in sys.path:
    sys.path.insert(0, str(MASTER_LOGIC_DIR))

from chronology_affiliation_rules import apply_expert_rules, normalize_estimated_dates
from activity_hierarchy import sort_source_rows, source_metadata

ACTIVITY_INDEX = BASE_DIR.parent / "MASTER excels & logic" / "activity_index.xlsx"
OUTPUT_XLSX = BASE_DIR / "la_batch5_audit_workbook.xlsx"
CLEAN_OUTPUT_XLSX = BASE_DIR / "la_clean_submission_format.xlsx"

FOLDER_TYPE = "LA"
MAX_PAGES_PER_PDF = 16
SKIP_UNKNOWN_SITE_IDS = True
FLAG_LOWER_PRIORITY_CONFLICTS = False

# Project records use Zone 13.
EXPECTED_UTM_ZONE = "13"
REQUIRE_EXPECTED_UTM_ZONE = True

# Phase 2C: OCR fallback for scanned/handwritten legacy LA forms.
# This does not OCR everything. It only OCRs PDFs with very little embedded text.
ENABLE_PHASE2C_OCR = True
TESSERACT_CANDIDATES = [
    Path(os.environ.get("TESSERACT_EXE", "")) if os.environ.get("TESSERACT_EXE") else None,
    Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
    Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe\tesseract.exe"),
]
TESSERACT_EXE = next((path for path in TESSERACT_CANDIDATES if path and path.is_file()), Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"))
OCR_TEXT_MIN_LENGTH = 300
OCR_FAST_DPI_SCALE = 2.5
OCR_FALLBACK_DPI_SCALE = 3.25
OCR_MAX_PAGES_PER_PDF = 6
OCR_FAST_PSM = "6"
OCR_FALLBACK_PSM = "11"
OCR_SUBPROCESS_TIMEOUT_SECONDS = 120
OCR_CACHE_VERSION = "phase2c-v2-page-targeted"
OCR_CACHE_DIR = BASE_DIR / "ocr_cache"
OCR_FAILURE_LOG = OCR_CACHE_DIR / "ocr_failures.log"
OCR_FORCE_REBUILD = os.environ.get("LA_OCR_FORCE_REBUILD", "").strip().lower() in {"1", "true", "yes"}
OCR_STATS = {
    "cache_hits": 0,
    "cache_misses": 0,
    "pages_ocrd": 0,
    "failures": 0,
    "seconds": 0.0,
}

# Project-specific visual transcriptions, file hashes, and source-level
# corrections were removed from this distributable copy.
VERIFIED_SOURCE_UTM_TRANSCRIPTIONS = {}
VERIFIED_SOURCE_NRHP_TRANSCRIPTIONS = {}
VERIFIED_SOURCE_CULTURAL_AFFILIATION_TRANSCRIPTIONS = {}

# The example workbook uses 1993 as the standard end date for continuing/recent historic periods.
PRESENT_END_YEAR = 2024
# These prevent false positives like 1, 9, 89, 111, etc.
MIN_REASONABLE_AD_YEAR = 500
MAX_REASONABLE_AD_YEAR = PRESENT_END_YEAR
MIN_REASONABLE_BC_YEAR = -15000

FIELDS = [
    "LA No.",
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

FINAL_LA_COLUMNS = [
    "LA No.",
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

# Modern Laboratory of Anthropology PDF form widget names.
# Important corrections:
# - Text7 is NOT site name. It is Current Site Owner(s), so it is excluded.
# - Text2 is the modern Site Name(s) text field when it exists.
# - Text3 left-column fields are Other Site Number(s); right-column agency fields are excluded.
# - Text4.1 is Field Site Number in the recording section.
MODERN_LA_WIDGETS = {
    "LA No.": ["Text1", "Text13.0"],
    "Site Name(s)": ["Text2"],
    "Alternate Site Number(s) / Field Number(s)": [
        "Text3.0.0.0.0.0",
        "Text3.0.0.0.1.0",
        "Text4.1",
        "Text4.1.0",
    ],
    "Last Recording Year": ["Text5.2"],
    "UTM_Zone": ["Text22.1.0", "Text22.0.0"],
    "UTM_Easting": ["Text22.1.1", "Text22.0.1"],
    "UTM_Northing": ["Text22.1.2", "Text22.0.2"],

    # Batch 3 known modern-form fields.
    # Text42 = Total Number of Defined Components on the standard LA form.
    # Text44 = other affiliation text for Component #1.
    # Text45 = earliest period for Component #1.
    # Text46/Text47 = begin/end dates for Component #1.
    # Text57/Text58/Text59 often hold period/date text for Component #2.
    "Component Count": ["Text42"],
    "Cultural Affiliation Text": ["Text44"],
    "Component Period Text": ["Text45", "Text57", "Text58"],
    "Component Date Fields": ["Text46", "Text47", "Text59"],
}

ALLOWED_NRHP_VALUES = {"Eligible", "Not Eligible", "Undetermined"}
ALLOWED_CRITERIA_VALUES = {"A", "B", "C", "D"}


# -----------------------------
# GENERAL HELPERS
# -----------------------------

def clean_text(value):
    if value is None:
        return ""
    value = str(value).replace("\u00a0", " ").replace("\t", " ")
    value = value.replace("\r", "\n")
    value = re.sub(r"[ \f\v]+", " ", value)
    return value.strip()


def excel_safe(value, max_len=32000):
    value = clean_text(value)
    if len(value) > max_len:
        return value[:max_len] + " ... [TRUNCATED]"
    return value


def digits_only(value):
    return re.sub(r"\D", "", clean_text(value))


def normalize_simple_value(value):
    value = clean_text(value)
    value = re.sub(r"\s+", " ", value)
    return value.strip(" :;,_-")


def normalize_site_id(value):
    return clean_text(value).upper().replace(" ", "")


def valid_la_site_id(site_id):
    return bool(re.fullmatch(r"LA\d+", normalize_site_id(site_id)))


def site_id_sort_key(site_id):
    site_id = normalize_site_id(site_id)
    match = re.fullmatch(r"LA(\d+)", site_id)
    if match:
        return (0, int(match.group(1)), site_id)
    return (1, 999999999, site_id)


def get_la_number_from_site_id(row):
    site_id = normalize_site_id(row.get("Site ID"))
    match = re.fullmatch(r"LA(\d+)", site_id)
    return match.group(1) if match else ""


def safe_int(value, default=999999):
    try:
        return int(float(value))
    except Exception:
        return default


def unique_preserve_order(values):
    output = []
    for value in values:
        if value not in output:
            output.append(value)
    return output


def is_valid_year(value):
    return bool(re.fullmatch(r"(18|19|20)\d{2}", clean_text(value)))


def is_valid_utm_zone(value):
    value = digits_only(value)
    if not value:
        return False
    try:
        zone = int(value)
    except ValueError:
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
    except ValueError:
        return False
    return 100000 <= easting <= 900000


def is_valid_northing(value):
    value = digits_only(value)
    if not re.fullmatch(r"\d{7}", value):
        return False
    try:
        northing = int(value)
    except ValueError:
        return False
    # New Mexico northings are generally in this range. This rejects false positives
    # such as 123, 3811, 43199, or section/page numbers.
    return 3000000 <= northing <= 4300000


def normalize_criteria_letters(value):
    value = clean_text(value).upper()
    letters = []
    for letter in re.findall(r"\b[A-D]\b", value):
        if letter not in letters:
            letters.append(letter)
    return ", ".join(letters)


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
# ACTIVITY INDEX READING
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
        rows.append(row)

    return rows


def resolve_pdf_path(row):
    # Prefer the exact path generated in activity_index.xlsx.
    full_path = clean_text(row.get("Full Path"))
    if full_path:
        path = Path(full_path)
        if path.exists():
            return path

    folder_type = clean_text(row.get("Folder Type")).upper()
    site_id = normalize_site_id(row.get("Site ID"))
    filename = clean_text(row.get("Original Filename"))

    folder_map = {
        "LA": "LA DOWNLOADS SORTED",
        "HCPI": "HCPI DOWNLOADS SORTED",
    }

    if folder_type in folder_map and filename:
        candidate = BASE_DIR / folder_map[folder_type] / site_id / filename
        if candidate.exists():
            return candidate

    # Last fallback: recursive search by filename in the project folder.
    if filename:
        matches = list(BASE_DIR.rglob(filename))
        if matches:
            return matches[0]

    return None


def get_la_rows(all_rows):
    la_rows = []
    skipped_rows = []

    for row in all_rows:
        folder_type = clean_text(row.get("Folder Type")).upper()
        site_id = normalize_site_id(row.get("Site ID"))

        if folder_type != FOLDER_TYPE:
            continue

        extractor_use = clean_text(row.get("Extractor Use"))
        if extractor_use and not extractor_use.lower().startswith("yes"):
            continue

        if SKIP_UNKNOWN_SITE_IDS and not valid_la_site_id(site_id):
            skipped = dict(row)
            skipped["Skip Reason"] = "Site ID is not a normal LA number"
            skipped_rows.append(skipped)
            continue

        la_rows.append(row)

    # The per-site order below is authoritative; this first pass only groups site IDs.
    la_rows.sort(key=lambda r: site_id_sort_key(r.get("Site ID")))
    return la_rows, skipped_rows


def group_rows_by_site(la_rows):
    groups = OrderedDict()

    for row in la_rows:
        site_id = normalize_site_id(row.get("Site ID"))
        groups.setdefault(site_id, []).append(row)

    for site_id, rows in groups.items():
        groups[site_id] = sort_source_rows(rows)

    return groups


# -----------------------------
# PDF READING
# -----------------------------

def is_priority_legacy_pdf(pdf_path):
    """No project-specific OCR targeting is included in this copy."""
    return False


def should_phase2c_ocr(embedded_pages_text, pdf_path=None):
    """
    OCR only when:
    - embedded text is thin, OR
    - the PDF meets an explicitly configured legacy-review rule.

    This keeps OCR targeted while preserving the general extraction flow.
    """
    if not ENABLE_PHASE2C_OCR:
        return False

    if pdf_path is not None and is_priority_legacy_pdf(pdf_path):
        return True

    embedded_text = clean_text("\n".join(embedded_pages_text))

    if len(embedded_text) < OCR_TEXT_MIN_LENGTH:
        return True

    # Embedded text can be present but useless OCR/noisy parsing.
    alpha_count = len(re.findall(r"[A-Za-z]", embedded_text))
    word_count = len(re.findall(r"[A-Za-z]{3,}", embedded_text))

    if alpha_count < 200 or word_count < 30:
        return True

    return False

def ocr_text_quality(text):
    cleaned = clean_text(text)
    return (
        len(cleaned),
        len(re.findall(r"[A-Za-z]", cleaned)),
        len(re.findall(r"[A-Za-z]{3,}", cleaned)),
    )


def ocr_text_is_useful(text):
    length, alpha_count, word_count = ocr_text_quality(text)
    return length >= 120 and alpha_count >= 70 and word_count >= 12


def ocr_cache_path(pdf_path, page_no, dpi_scale, psm):
    stat = pdf_path.stat()
    payload = {
        "cache_version": OCR_CACHE_VERSION,
        "path": str(pdf_path.resolve()),
        "mtime_ns": stat.st_mtime_ns,
        "size": stat.st_size,
        "page": page_no,
        "dpi_scale": dpi_scale,
        "psm": psm,
        "language": "eng",
    }
    key = hashlib.sha256(json.dumps(payload, sort_keys=True).encode("utf-8")).hexdigest()
    return OCR_CACHE_DIR / f"{key}.json", payload


def read_cached_ocr(pdf_path, page_no, dpi_scale, psm):
    if OCR_FORCE_REBUILD:
        return None
    cache_path, expected = ocr_cache_path(pdf_path, page_no, dpi_scale, psm)
    if not cache_path.is_file():
        return None
    try:
        cached = json.loads(cache_path.read_text(encoding="utf-8"))
        if cached.get("key") != expected:
            return None
        OCR_STATS["cache_hits"] += 1
        return clean_text(cached.get("text", ""))
    except Exception:
        return None


def write_cached_ocr(pdf_path, page_no, dpi_scale, psm, text):
    cache_path, payload = ocr_cache_path(pdf_path, page_no, dpi_scale, psm)
    OCR_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(
        json.dumps({"key": payload, "text": text}, ensure_ascii=False),
        encoding="utf-8",
    )


def log_ocr_failure(message):
    OCR_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    with OCR_FAILURE_LOG.open("a", encoding="utf-8") as handle:
        handle.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}\t{message}\n")
    OCR_STATS["failures"] += 1


def select_ocr_page_numbers(pdf_path, embedded_page_texts, site_id=""):
    """Select only pages likely to improve a record after embedded-text review."""
    if not embedded_page_texts:
        return []

    if is_priority_legacy_pdf(pdf_path):
        # The two-page `_a` files contain the actual handwritten site form on
        # page 1; page 2 is normally a map. The shared 16-page `_b` crosswalks
        # already contain usable embedded OCR and are parsed without rerendering.
        if pdf_path.stem.lower().endswith("_a"):
            return [1]

        selected = []
        site_digits = digits_only(site_id)
        for index, text in enumerate(embedded_page_texts, start=1):
            if site_digits and site_digits in digits_only(text) and not ocr_text_is_useful(text):
                selected.append(index)
        return selected[:OCR_MAX_PAGES_PER_PDF]

    selected = []
    for index, text in enumerate(embedded_page_texts, start=1):
        if not ocr_text_is_useful(text):
            selected.append(index)
        if len(selected) >= min(2, OCR_MAX_PAGES_PER_PDF):
            break
    return selected


def run_tesseract(image_path, output_base, psm):
    cmd = [
        str(TESSERACT_EXE),
        str(image_path),
        str(output_base),
        "-l",
        "eng",
        "--psm",
        str(psm),
    ]
    completed = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        check=False,
        timeout=OCR_SUBPROCESS_TIMEOUT_SECONDS,
    )
    txt_path = output_base.with_suffix(".txt")
    if completed.returncode == 0 and txt_path.exists():
        return txt_path.read_text(encoding="utf-8", errors="replace"), ""
    return "", clean_text(completed.stderr) or f"Tesseract exited {completed.returncode}"


def ocr_pdf_pages_with_tesseract(pdf_path, page_numbers):
    """OCR selected pages with persistent page/configuration caching."""
    if not TESSERACT_EXE.is_file():
        return "", f"Tesseract executable not found: {TESSERACT_EXE}"
    if not page_numbers:
        return "", ""

    started = time.perf_counter()
    ocr_chunks = []
    errors = []

    try:
        doc = fitz.open(str(pdf_path))
        try:
            with tempfile.TemporaryDirectory() as tmpdir_value:
                tmpdir = Path(tmpdir_value)
                for page_no in sorted(set(page_numbers)):
                    if not 1 <= page_no <= len(doc):
                        continue

                    page_started = time.perf_counter()
                    fast_text = read_cached_ocr(pdf_path, page_no, OCR_FAST_DPI_SCALE, OCR_FAST_PSM)
                    cache_state = "hit" if fast_text is not None else "miss"

                    if fast_text is None:
                        OCR_STATS["cache_misses"] += 1
                        page = doc[page_no - 1]
                        fast_image = tmpdir / f"page_{page_no:03d}_fast.png"
                        page.get_pixmap(
                            matrix=fitz.Matrix(OCR_FAST_DPI_SCALE, OCR_FAST_DPI_SCALE),
                            alpha=False,
                        ).save(str(fast_image))
                        try:
                            fast_text, error = run_tesseract(
                                fast_image,
                                tmpdir / f"page_{page_no:03d}_psm{OCR_FAST_PSM}",
                                OCR_FAST_PSM,
                            )
                        except subprocess.TimeoutExpired:
                            fast_text, error = "", f"Tesseract timeout after {OCR_SUBPROCESS_TIMEOUT_SECONDS}s"
                        if error:
                            message = f"{pdf_path} page {page_no} PSM {OCR_FAST_PSM}: {error}"
                            log_ocr_failure(message)
                            errors.append(message)
                        else:
                            write_cached_ocr(pdf_path, page_no, OCR_FAST_DPI_SCALE, OCR_FAST_PSM, fast_text)
                            OCR_STATS["pages_ocrd"] += 1

                    selected_text = fast_text or ""
                    selected_psm = OCR_FAST_PSM

                    if not ocr_text_is_useful(selected_text):
                        fallback_text = read_cached_ocr(
                            pdf_path, page_no, OCR_FALLBACK_DPI_SCALE, OCR_FALLBACK_PSM
                        )
                        fallback_state = "hit" if fallback_text is not None else "miss"
                        if fallback_text is None:
                            OCR_STATS["cache_misses"] += 1
                            page = doc[page_no - 1]
                            fallback_image = tmpdir / f"page_{page_no:03d}_fallback.png"
                            page.get_pixmap(
                                matrix=fitz.Matrix(OCR_FALLBACK_DPI_SCALE, OCR_FALLBACK_DPI_SCALE),
                                alpha=False,
                            ).save(str(fallback_image))
                            try:
                                fallback_text, error = run_tesseract(
                                    fallback_image,
                                    tmpdir / f"page_{page_no:03d}_psm{OCR_FALLBACK_PSM}",
                                    OCR_FALLBACK_PSM,
                                )
                            except subprocess.TimeoutExpired:
                                fallback_text, error = "", f"Tesseract timeout after {OCR_SUBPROCESS_TIMEOUT_SECONDS}s"
                            if error:
                                message = f"{pdf_path} page {page_no} PSM {OCR_FALLBACK_PSM}: {error}"
                                log_ocr_failure(message)
                                errors.append(message)
                            else:
                                write_cached_ocr(
                                    pdf_path, page_no, OCR_FALLBACK_DPI_SCALE, OCR_FALLBACK_PSM, fallback_text
                                )
                                OCR_STATS["pages_ocrd"] += 1
                        if ocr_text_quality(fallback_text or "") > ocr_text_quality(selected_text):
                            selected_text = fallback_text or ""
                            selected_psm = OCR_FALLBACK_PSM
                        cache_state = f"fast {cache_state}; fallback {fallback_state}"

                    if clean_text(selected_text):
                        ocr_chunks.append(
                            f"\n--- OCR PAGE {page_no} ---\n[PSM {selected_psm}]\n{selected_text}"
                        )

                    elapsed = time.perf_counter() - page_started
                    print(
                        f"    OCR {pdf_path.name} page {page_no}/{len(doc)}: cache {cache_state}; "
                        f"selected PSM {selected_psm}; {elapsed:.2f}s",
                        flush=True,
                    )
        finally:
            doc.close()
    except Exception as error:
        message = f"OCR read error for {pdf_path}: {error}"
        log_ocr_failure(message)
        return "", message

    elapsed = time.perf_counter() - started
    OCR_STATS["seconds"] += elapsed
    return "\n".join(ocr_chunks), " | ".join(errors)


def extract_loa_feature_rows_from_page(page, page_no):
    """Read the fixed-column Section 10 table from legacy LOA site forms."""
    page_text = page.get_text("text") or ""
    lower = page_text.lower()
    if (
        "feature data" not in lower
        or "feature type" not in lower
        or "reliability of" not in lower
        or "identification" not in lower
        or "number of associated" not in lower
    ):
        return []

    words = page.get_text("words") or []
    if not words:
        return []

    word_items = []
    for word in words:
        x0, y0, x1, y1, token, block_no, line_no, word_no = word
        word_items.append({
            "x0": float(x0),
            "y0": float(y0),
            "x1": float(x1),
            "y1": float(y1),
            "token": clean_text(token),
        })

    # OCR text layers often assign each table column to a different PDF block.
    # Reconstruct visual rows by y-position instead of trusting block/line IDs.
    lines = []
    for item in sorted(word_items, key=lambda value: (value["y0"], value["x0"])):
        target = next((line for line in lines if abs(line["anchor_y"] - item["y0"]) <= 2.5), None)
        if target is None:
            target = {"anchor_y": item["y0"], "items": []}
            lines.append(target)
        target["items"].append(item)

    ordered_lines = []
    for line in lines:
        line_words = line["items"]
        line_words = sorted(line_words, key=lambda item: item["x0"])
        ordered_lines.append({
            "words": line_words,
            "y0": min(item["y0"] for item in line_words),
            "y1": max(item["y1"] for item in line_words),
            "text": clean_text(" ".join(item["token"] for item in line_words)),
        })
    ordered_lines.sort(key=lambda item: (item["y0"], item["words"][0]["x0"]))

    header_lines = [
        line for line in ordered_lines
        if "feature type" in line["text"].lower()
    ]
    if not header_lines:
        return []
    header_bottom = max(line["y1"] for line in header_lines)

    stop_y = page.rect.height
    for line in ordered_lines:
        if line["y0"] <= header_bottom:
            continue
        line_lower = line["text"].lower()
        if line_lower.startswith("*(enter") or line_lower.startswith("for associated components") or line_lower.startswith("feature id") or line_lower.startswith("11."):
            stop_y = min(stop_y, line["y0"])

    width = float(page.rect.width)
    feature_max_x = width * 0.35
    reliability_max_x = width * 0.55
    count_max_x = width * 0.74
    rows = []

    for line in ordered_lines:
        if line["y0"] <= header_bottom + 1 or line["y0"] >= stop_y:
            continue
        feature_tokens = [item["token"] for item in line["words"] if item["x0"] < feature_max_x]
        reliability_tokens = [
            item["token"] for item in line["words"]
            if feature_max_x <= item["x0"] < reliability_max_x
        ]
        count_tokens = [
            item["token"] for item in line["words"]
            if reliability_max_x <= item["x0"] < count_max_x
        ]
        component_tokens = [item["token"] for item in line["words"] if item["x0"] >= count_max_x]

        feature_type = clean_text(" ".join(feature_tokens)).strip(" _-")
        count_match = next((digits_only(token) for token in count_tokens if digits_only(token)), "")
        if not feature_type or not count_match:
            continue
        if feature_type.lower() in {"feature", "feature type", "features", "many -- see narrative, and site map"}:
            continue
        if not 1 <= int(count_match) <= 50:
            continue

        rows.append({
            "page": page_no,
            "feature_type": feature_type,
            "reliability": clean_text(" ".join(reliability_tokens)).strip(" _-"),
            "observed_count": count_match,
            "associated_component": clean_text(" ".join(component_tokens)).strip(" _-"),
        })

    return rows


def read_pdf_text_and_widgets(pdf_path, site_id=""):
    pages_text = []
    embedded_page_texts = []
    widgets = []

    doc = fitz.open(str(pdf_path))
    try:
        page_count = len(doc)
        pages_to_read = page_count if MAX_PAGES_PER_PDF is None else min(page_count, MAX_PAGES_PER_PDF)

        for page_index in range(pages_to_read):
            page = doc[page_index]
            page_no = page_index + 1

            page_text = page.get_text("text") or ""
            for feature_row in extract_loa_feature_rows_from_page(page, page_no):
                page_text += (
                    "\n[LOA FEATURE ROW "
                    f"page={feature_row['page']}] "
                    f"type={feature_row['feature_type']} | "
                    f"reliability={feature_row['reliability']} | "
                    f"count={feature_row['observed_count']} | "
                    f"component={feature_row['associated_component']}"
                )
            embedded_page_texts.append(page_text)
            pages_text.append(f"\n--- PAGE {page_no} ---\n{page_text}")

            try:
                for widget in page.widgets() or []:
                    field_name = clean_text(widget.field_name)
                    field_value = clean_text(widget.field_value)
                    if not field_name:
                        continue

                    rect = widget.rect
                    widgets.append({
                        "page": page_no,
                        "field_name": field_name,
                        "field_value": field_value,
                        "value_lower": field_value.lower(),
                        "x0": float(rect.x0),
                        "y0": float(rect.y0),
                        "x1": float(rect.x1),
                        "y1": float(rect.y1),
                    })
            except Exception:
                pass
    finally:
        doc.close()

    widget_text = []
    for widget in widgets:
        field_value = clean_text(widget["field_value"])
        if field_value and field_value.lower() not in {"off", "no", "none"}:
            widget_text.append(
                f"[FORM FIELD page {widget['page']}] {widget['field_name']}: {field_value}"
            )

    ocr_text = ""
    ocr_note = ""

    if should_phase2c_ocr(pages_text, pdf_path):
        page_numbers = select_ocr_page_numbers(pdf_path, embedded_page_texts, site_id)
        ocr_text, ocr_error = ocr_pdf_pages_with_tesseract(pdf_path, page_numbers)
        if ocr_error:
            ocr_note = f"\n--- PHASE 2C OCR NOTE ---\n{ocr_error}"
        elif clean_text(ocr_text):
            ocr_note = (
                "\n--- PHASE 2C OCR NOTE ---\nTargeted cached OCR text appended after embedded-text review."
            )

    combined_text = "\n".join(pages_text + widget_text + [ocr_note, ocr_text])
    return combined_text, widgets


def is_checked_widget(widget):
    value = clean_text(widget.get("field_value")).lower()
    return value in {"yes", "on", "1", "true", "checked", "selected"}


def get_widget_value(widgets, allowed_names):
    allowed = set(allowed_names)
    for widget in widgets:
        if widget["field_name"] in allowed:
            value = clean_text(widget["field_value"])
            if value and value.lower() not in {"off", "no", "none"}:
                return value, f"form field {widget['field_name']} on page {widget['page']}"
    return "", ""


def get_all_widget_values(widgets, allowed_names):
    allowed = set(allowed_names)
    values = []
    for widget in widgets:
        if widget["field_name"] in allowed:
            value = clean_text(widget["field_value"])
            if value and value.lower() not in {"off", "no", "none"}:
                values.append((value, f"form field {widget['field_name']} on page {widget['page']}"))
    return values


# -----------------------------
# FIELD-SPECIFIC CLEANING
# -----------------------------

def clean_site_name_candidate(value):
    """
    Return a site name only when it looks like a real filled value.

    This is intentionally strict. Blank modern forms often produce false values like:
    - (s)
    - Site Update?
    - []Site Update? (do Sections 1-4)
    - OCR junk such as U,j or t I O I 2 5
    """
    value = normalize_simple_value(value)
    if not value:
        return ""

    value = value.replace("☐", "").replace("☑", "").replace("□", "").replace("■", "")
    value = re.sub(r"^\s*\[?x\]?\s*", "", value, flags=re.IGNORECASE)
    value = normalize_simple_value(value)

    # Remove a captured printed label if it somehow came along with the value.
    value = re.sub(
        r"^site\s+name\s*\(?\s*s\s*\)?\s*[:\-]?\s*",
        "",
        value,
        flags=re.IGNORECASE,
    )
    value = normalize_simple_value(value)

    if not value:
        return ""

    lower = value.lower().strip()
    compact = re.sub(r"[^a-z0-9]", "", lower)

    exact_bad = {
        "s",
        "(s)",
        "sitename",
        "sitenames",
        "sitename(s)",
        "siteupdate",
        "siteupdate?",
        "update",
        "yes",
        "no",
        "x",
        "na",
        "n/a",
        "none",
        "unknown",
        "notlisted",
        "notapplicable",
        "major",
        "drainage",
        "unitno",
        "nanbearchaeologicalsurveyform",
        "sitesurveyform",
    }
    if lower in exact_bad or compact in exact_bad:
        return ""

    bad_fragments = [
        "site update",
        "do sections",
        "sections 1-4",
        "other site number",
        "agency assigning",
        "current site owner",
        "site owner",
        "site type",
        "occupation type",
        "field number",
        "field site number",
        "other inst",
        "i.o.",
        "location of property",
        "owner",
        "recording date",
        "la number",
        "site marker",
        "checkbox",
        "check box",
        "national register",
        "eligibility",
        "utm",
        "zone",
        "easting",
        "northing",
        "condition",
        "shpo",
        "consultation",
        "physical description",
        "assemblage",
        "cultural/temporal",
        "feature data",
    ]
    if any(fragment in lower for fragment in bad_fragments):
        return ""

    if re.match(r"^\d+\s*\.\s*", value):
        return ""

    if len(value) > 120:
        return ""

    # Must contain letters, and at least one real word-like token.
    if not re.search(r"[A-Za-z]", value):
        return ""

    word_tokens = re.findall(r"[A-Za-z]{2,}", value)
    long_word_tokens = re.findall(r"[A-Za-z]{3,}", value)
    if not word_tokens:
        return ""
    if not long_word_tokens and len(value) < 8:
        return ""

    # Reject OCR strings made mostly of isolated one-character tokens.
    tokens = re.findall(r"[A-Za-z0-9]+", value)
    if tokens:
        one_char_tokens = [token for token in tokens if len(token) == 1]
        if len(tokens) >= 4 and len(one_char_tokens) / len(tokens) >= 0.6 and not long_word_tokens:
            return ""

    return value


def clean_other_site_candidate(value, row):
    value = normalize_simple_value(value)
    if not value:
        return ""

    lower = value.lower()
    la_number = get_la_number_from_site_id(row)

    bad_fragments = [
        "agency assigning",
        "current site owner",
        "site type",
        "occupation type",
        "site marker",
        "recorder",
        "recording date",
        "surface visibility",
        "remarks",
        "other inst",
        "utm",
        "zone",
        "easting",
        "northing",
        "condition",
        "shpo",
        "consultation",
        "location",
        "physical description",
        "assemblage",
        "cultural/temporal",
        "feature data",
        "recommendations",
        "eligibility",
        "national register",
        "page",
    ]
    if any(fragment in lower for fragment in bad_fragments):
        return ""

    if lower in {"n/a", "na", "none", "unknown", "not listed", "not applicable"}:
        return ""

    if re.match(r"^\d+\s*\.\s*", value):
        return ""

    if len(value) > 80:
        return ""
    
    # Reject obvious OCR junk with too much punctuation/symbol noise.
    symbol_count = len(re.findall(r"[^A-Za-z0-9\s:/#.-]", value))
    alnum_count = len(re.findall(r"[A-Za-z0-9]", value))
    punct_count = len(re.findall(r"[^\w\s]", value))

    if alnum_count == 0:
        return ""

    if symbol_count / max(alnum_count, 1) > 0.15:
        return ""

    if punct_count / max(alnum_count, 1) > 0.35:
        return ""

    # Reject OCR fragments with multiple suspicious punctuation marks.
    if len(re.findall(r"[\"'$*]", value)) > 0:
        return ""
    
    # Reject mostly-word OCR fragments unless they look like real ID patterns.
    looks_like_id = bool(
        re.search(r"\d", value)
        and re.search(r"[A-Za-z]", value)
        and len(value) <= 40
    )

    if re.search(r"[A-Za-z]{5,}", value) and not looks_like_id:
        return ""

    # Single-digit values are too ambiguous for automated final submission.
    # They may be real field numbers, but they should be manually entered if confirmed.
    if re.fullmatch(r"\d", value):
        return ""

    # Do not treat the LA number itself as an other number.
    if la_number and digits_only(value) == la_number and re.fullmatch(r"(?:LA\s*)?\d+", value, flags=re.IGNORECASE):
        return ""

    return value


def normalize_cultural_affiliation_value(value):
    """
    Conservative normalization for LA clean output.
    Keep explicit source affiliations when the form gives them (for example,
    Anasazi or Archaic) instead of converting period names into affiliations.
    """
    value = normalize_simple_value(value)
    if not value:
        return ""

    lower = value.lower()

    if "paleoindian" in lower:
        return "Paleoindian"
    if "archaic" in lower:
        return "Archaic"
    if "anasazi" in lower or "axiasazi" in lower:
        return "Anasazi"
    if "ancestral pueblo" in lower or "puebloan" in lower:
        return "Ancestral Pueblo"
    if any(term in lower for term in ["historic pueblo", "tewa", "pueblo revolt", "spanish contact", "spanish colonial"]):
        return "Historic Pueblo"
    if "navajo" in lower:
        return "Navajo"
    if "apache" in lower:
        return "Apache"
    if "ute" in lower:
        return "Ute"
    if "unknown historic" in lower:
        return "Unknown Historic"
    if "unknown prehistoric" in lower or "unknown prehispanic" in lower or "unknown prehispanc" in lower:
        return "Unknown Prehispanic"
    if lower == "unknown" or "unknown affiliation" in lower:
        return "Unknown"
    if any(term in lower for term in ["hispanic", "anglo", "euroamerican", "euro-american"]):
        return "Unknown Historic"

    return ""

def map_cultural_checkbox(widget):
    """
    Map checked cultural affiliation boxes on modern LA component forms.
    This uses checkbox position because many modern forms expose checkboxes only by generic names.
    It is intentionally limited to the Cultural Affiliation rows.
    """
    if not is_checked_widget(widget):
        return ""

    x = widget["x0"]
    y = widget["y0"]

    # Component #1 page layout: y around 430, 448, 463.
    # Component #2 / extra component layout: y around 97, 112, 127.
    row = None
    if 426 <= y <= 442 or 92 <= y <= 107:
        row = 1
    elif 443 <= y <= 458 or 108 <= y <= 123:
        row = 2
    elif 459 <= y <= 475 or 124 <= y <= 140:
        row = 3

    if row is None:
        return ""

    if row == 1:
        if x < 210:
            return "Paleoindian"
        if x < 280:
            return "Archaic"
        if x < 350:
            return "Ancestral Pueblo"
        if x < 480:
            return "Ancestral Pueblo"
        return "Ancestral Pueblo"

    if row == 2:
        if x < 120:
            return "Ancestral Pueblo"  # Casas Grandes is prehistoric; examples normalize broadly.
        if x < 215:
            return "Ancestral Pueblo"  # Plains Village, broad prehistoric normalization.
        if x < 300:
            return "Archaic"  # Plains Nomad; closest available example category.
        if x < 370:
            return "Navajo"
        if x < 440:
            return "Apache"
        if x < 500:
            return "Ute"
        # Pueblo on the first component page is usually prehistoric/ancestral;
        # Pueblo on later component pages is usually historic Pueblo.
        if widget.get("page") == 6 or y > 400:
            return "Ancestral Pueblo"
        return "Historic Pueblo"

    if row == 3:
        if x < 80:
            return "Historic Pueblo"  # Context-specific classification is intentionally omitted.
        if x < 180:
            return "Unknown Historic"
        if x < 270:
            return "Unknown"
        return ""  # Other affiliation must be supported by text field, not by checkbox alone.

    return ""


def find_utm_triplet_candidates(text):
    candidates = []
    patterns = [
        # Standard text with labels and optional E/N prefixes.
        r"GPS-based\s+Coordinates[\s\S]{0,120}?Zone\s*[:_]?\s*(\d{1,2})\s*[A-Z]?[\s,;]*E\s*[:_]?\s*([0-9][0-9\s,_]{4,16})\s*N\s*[:_]?\s*([0-9][0-9\s,_]{5,18})",
        r"UTM[\s\S]{0,260}?Zone\s*[:_]?\s*(\d{1,2})\s*[A-Z]?[\s,;_]*E(?:asting)?\s*[:_]?\s*E?[_\s]*([0-9][0-9\s,_]{4,16})\s*N(?:orthing)?\s*[:_]?\s*N?[_\s]*([0-9][0-9\s,_]{5,18})",
        r"Zone\s*[:_]?\s*(\d{1,2})\s*[A-Z]?[\s,;_]+E(?:asting)?\s*[:_]?\s*E?[_\s]*([0-9][0-9\s,_]{4,16})\s*N(?:orthing)?\s*[:_]?\s*N?\s*([0-9][0-9\s,_]{5,18})",
        # Compact forms often in narratives.
        r"UTM\s+Zone\s*(\d{1,2})[\s,;]+(?:Easting\s*)?E?\s*([0-9]{6})[\s,;]+(?:Northing\s*)?N?\s*([0-9]{7})",
    ]
    for pattern in patterns:
        for match in re.finditer(pattern, text, flags=re.IGNORECASE):
            zone = digits_only(match.group(1))
            easting = digits_only(match.group(2))
            northing = digits_only(match.group(3))
            candidates.append((zone, easting, northing, f"regex UTM triplet: {pattern}"))
    return candidates

def find_la_coordinate_row_for_site(text, row):
    """
    Phase 2C generalized coordinate-table fallback.

    Looks for table/concordance rows where the current LA number appears near
    a valid UTM easting/northing pair. This is designed for legacy scanned/OCR
    tables like:

        SITE_ID FIELD_ID <easting>E, <northing>N
        LA SITE_ID <easting> E <northing> N
        SITE_ID ... <easting>E ... <northing>N

    It is intentionally tied to the current LA number so it does not borrow
    coordinates from neighboring rows.
    """
    la_number = get_la_number_from_site_id(row)
    if not la_number:
        return "", "", "", ""

    raw_text = clean_text(text)
    if not raw_text:
        return "", "", "", ""

    # Normalize OCR spacing but keep line boundaries for row-based parsing.
    lines = []
    for line in raw_text.splitlines():
        line = clean_text(line)
        if line:
            lines.append(line)

    # Include sliding windows because OCR often splits one table row across lines.
    windows = []

    for idx, line in enumerate(lines):
        windows.append(line)

        if idx + 1 < len(lines):
            windows.append(line + " " + lines[idx + 1])

        if idx + 2 < len(lines):
            windows.append(line + " " + lines[idx + 1] + " " + lines[idx + 2])

    # Also include page-wide flattened text as a last resort.
    flattened = re.sub(r"[,\t]+", " ", raw_text)
    flattened = re.sub(r"\s+", " ", flattened)
    windows.append(flattened)

    la_patterns = [
        rf"\bLA\s*0*{re.escape(la_number)}\b",
        rf"\b0*{re.escape(la_number)}\b",
    ]

    for window in windows:
        window_clean = clean_text(window)
        if not window_clean:
            continue

        if not any(re.search(pattern, window_clean, flags=re.IGNORECASE) for pattern in la_patterns):
            continue

        # Avoid grabbing huge unrelated spans when using flattened text.
        la_match = re.search(rf"(?:LA\s*)?0*{re.escape(la_number)}", window_clean, flags=re.IGNORECASE)
        if not la_match:
            continue

        context = window_clean[la_match.start(): la_match.start() + 260]

        # Common coordinate patterns after the LA number.
        coordinate_patterns = [
            r"(?:Zone\s*13\s*)?(?:X?29\s*SF\s*[0-9O]{1,3}|SF\s*[0-9O]{1,3})?\s*([0-9]{6})\s*E?\s*[, ]+\s*([0-9]{7})\s*N?",
            r"(?:Easting\s*)?([0-9]{6})\s*(?:E|mE)?\s*[, ]+\s*(?:Northing\s*)?([0-9]{7})\s*(?:N|mN)?",
            r"E\s*[:\-]?\s*([0-9]{6})\s+N\s*[:\-]?\s*([0-9]{7})",
        ]

        for pattern in coordinate_patterns:
            match = re.search(pattern, context, flags=re.IGNORECASE)
            if not match:
                continue

            easting = digits_only(match.group(1))
            northing = digits_only(match.group(2))

            if is_valid_easting(easting) and is_valid_northing(northing):
                return "13", easting, northing, "Phase 2C coordinate table row matched current LA number"

    return "", "", "", ""

def extract_cultural_affiliation(text, widgets, row):
    values = []
    evidence_parts = []

    def add_value(raw_value, evidence):
        normalized = normalize_cultural_affiliation_value(raw_value)
        if normalized and normalized not in values:
            values.append(normalized)
            evidence_parts.append(evidence)

    # 1) Explicit filled widget text fields.
    safe_field_names = [
        "Text44",  # explicit other affiliation / written cultural affiliation
        "Text57",
        "Text58",
    ]
    for raw_value, evidence in get_all_widget_values(widgets, safe_field_names):
        add_value(raw_value, evidence)

    if values:
        return ", ".join(values), "; ".join(evidence_parts)

    # 2) Text-form fallback for older/non-widget LA forms.
    # Limit to Section 9 / Cultural Temporal context to avoid option labels elsewhere.
    contexts = []
    for page_no in range(1, MAX_PAGES_PER_PDF + 1):
        page_text = get_page_text(text, page_no)
        if not page_text:
            continue
        lower = page_text.lower()
        if "cultural/temporal" in lower or "cultural affiliation" in lower or "number of defined components" in lower:
            contexts.append(page_text)
    context_text = "\n".join(contexts) or text

    # Pattern for checkbox forms, e.g. "[x]Anasazi" near Cultural Affiliation.
    for match in re.finditer(
        r"Cultural\s+Affiliation[\s\S]{0,350}?\[[xX]\]\s*"
        r"(Paleoindian|Archaic|Anasazi|Axiasazi|Pueblo|Navajo|Apache|Ute|Hispanic|Anglo/Euro-American|Unknown\s+affiliation)",
        context_text,
        flags=re.IGNORECASE,
    ):
        add_value(match.group(1), "checked Cultural Affiliation option in Section 9 text")

    # Pattern for rewritten/simple forms, e.g. "Cultural Affiliation: Archaic".
    for match in re.finditer(
        r"Cultural\s+Affiliation\s*[:\-]\s*([^\n\r]+)",
        context_text,
        flags=re.IGNORECASE,
    ):
        candidate = re.split(
            r"\b(?:Other\s+Affiliation|Basis\s+for\s+Temporal|Period\s+of\s+Occupation|Site/Component\s+Type)\b",
            match.group(1),
            maxsplit=1,
            flags=re.IGNORECASE,
        )[0]
        add_value(candidate, "same-line Cultural Affiliation text")

    if values:
        return ", ".join(values), "; ".join(unique_preserve_order(evidence_parts))

    # Phase 2C legacy fallback:
    # Biscuit, Wiyo, Pueblo period, and fieldhouse/room-debris contexts in this LA corpus
    # are safely broad Ancestral Pueblo indicators.
    legacy_lower = text.lower()

    if any(term in legacy_lower for term in ["biscuit", "wiyo", "pueblo iii", "pueblo iv", "p iii", "p-iii", "p iv", "p-iv"]):
        if any(term in legacy_lower for term in ["fieldhouse", "field house", "room debris", "sherd", "lithic", "site description"]):
            return "Ancestral Pueblo", "Phase 2C legacy temporal/artifact terms"

    return "", ""

def clean_component_candidate(value):
    value = normalize_simple_value(value)

    if not value:
        return ""

    lower = value.lower()

    bad_fragments = [
        "component type",
        "choose one",
        "see nmcris",
        "remarks",
        "associated phase",
        "feature data",
        "reliable",
        "observed",
        "component nos",
        "feature id",
        "notes",
        "section",
        "page",
        "la number",
        "field number",
    ]

    if any(fragment in lower for fragment in bad_fragments):
        return ""

    if len(value) > 80:
        return ""

    if not re.search(r"[A-Za-z]", value):
        return ""

    return value


def normalize_site_component(value):
    value = normalize_simple_value(value)
    lower = value.lower()

    component_map = [
        ("agricultural field", "Agricultural Field"),
        ("gravel garden", "Gravel Mulch Garden"),
        ("midden", "Midden"),
        ("kiva", "Kiva"),
        ("field unit", "Field Unit"),
        ("room block", "Roomblock"),
        ("roomblock", "Roomblock"),
        ("rooms", "Room Debris"),
        ("room", "Room Debris"),
        ("pottery", "Artifact Scatter"),
        ("fieldhouse", "Field House"),
        ("field house", "Field House"),
        ("field-house", "Field House"),
        ("room debris", "Room Debris"),
        ("room rubble", "Room Debris"),
        ("pithouse", "Pithouse"),
        ("pit house", "Pithouse"),
        ("lithic debris", "Artifact Scatter"),
        ("lithic scatter", "Artifact Scatter"),
        ("sherd scatter", "Artifact Scatter"),
        ("ceramic scatter", "Artifact Scatter"),
        ("pottery scatter", "Artifact Scatter"),
        ("artifact scatter w/features", "Artifact Scatter with Features"),
        ("artifact scatter with features", "Artifact Scatter with Features"),
        ("artifact scatter", "Artifact Scatter"),
        ("simple feature", "Simple Feature"),
        ("single residence", "Single Residence"),
        ("multiple residence", "Multiple Residence"),
        ("residential complex", "Residential Complex/Community"),
        ("community", "Residential Complex/Community"),
        ("industrial", "Industrial"),
        ("military", "Military"),
        ("ranching", "Ranching/Agricultural"),
        ("agricultural", "Ranching/Agricultural"),
        ("transportation", "Transportation/Communication"),
        ("communication", "Transportation/Communication"),
        ("commercial", "Commercial"),
        ("governmental", "Governmental"),
        ("ceremonial", "Ceremonial"),
    ]

    for fragment, normalized in component_map:
        if fragment in lower:
            return normalized

    return ""


def normalize_feature_type(value):
    value = normalize_simple_value(value)

    if not value:
        return ""

    lower = value.lower()

    feature_map = [
        ("midden", "Midden"),
        ("roomblock", "Roomblock"),
        ("room block", "Roomblock"),
        ("kiva", "Kiva"),
        ("structure", "Structure"),
        ("hearth", "Hearth"),
        ("pit", "Pit"),
        ("thermal", "Thermal Feature"),
        ("rock art", "Rock Art"),
        ("petroglyph", "Rock Art"),
        ("pictograph", "Rock Art"),
        ("road", "Road"),
        ("trail", "Trail"),
        ("wall", "Wall"),
        ("foundation", "Foundation"),
        ("terrace", "Terrace"),
        ("field house", "Field House"),
        ("fieldhouse", "Field House"),
        ("sherd", "Artifact Scatter"),
        ("artifact scatter", "Artifact Scatter"),
        ("lithic scatter", "Artifact Scatter"),
        ("ceramic scatter", "Artifact Scatter"),
    ]

    for fragment, normalized in feature_map:
        if fragment in lower:
            return normalized

    # Accept short explicit feature labels, but reject paragraph-like text.
    if len(value) <= 40 and re.search(r"[A-Za-z]", value):
        return value

    return ""


def extract_feature_rows_from_widgets(widgets):
    """
    Modern LA forms often expose feature-table fields as Text63...
    Example from LA17:
      Text63.0.0 = Midden
      Text63.0.1.0.0 = 1
    This function groups those widget values into feature rows conservatively.
    """
    rows = defaultdict(list)

    for widget in widgets:
        name = clean_text(widget.get("field_name"))
        value = clean_text(widget.get("field_value"))

        if not name.startswith("Text63"):
            continue

        if not value or value.lower() in {"off", "no", "none"}:
            continue

        match = re.match(r"Text63\.(\d+)", name)

        if not match:
            continue

        row_id = match.group(1)
        rows[row_id].append(value)

    feature_rows = []

    for row_id, values in rows.items():
        feature_type = ""
        observed_count = ""

        for value in values:
            candidate_type = normalize_feature_type(value)

            if candidate_type and not digits_only(value):
                feature_type = candidate_type

            if re.fullmatch(r"\d+", clean_text(value)):
                observed_count = clean_text(value)

        if feature_type:
            feature_rows.append({
                "row_id": row_id,
                "feature_type": feature_type,
                "observed_count": observed_count,
            })

    return feature_rows


def count_features_from_rows(feature_rows):
    total = 0

    for row in feature_rows:
        observed = clean_text(row.get("observed_count"))

        if observed and observed.isdigit():
            total += int(observed)
        else:
            total += 1

    return total


def extract_loa_feature_rows_from_text(text):
    rows = []
    pattern = re.compile(
        r"\[LOA FEATURE ROW page=(\d+)\]\s*"
        r"type=([^|\n]+)\|\s*reliability=([^|\n]*)\|\s*"
        r"count=(\d+)\s*\|\s*component=([^\n]*)",
        flags=re.IGNORECASE,
    )
    for match in pattern.finditer(text):
        rows.append({
            "page": int(match.group(1)),
            "feature_type": clean_text(match.group(2)),
            "reliability": clean_text(match.group(3)),
            "observed_count": clean_text(match.group(4)),
            "associated_component": clean_text(match.group(5)),
        })
    return rows

# -----------------------------
# FIELD EXTRACTORS
# -----------------------------

def extract_number_of_features(text, widgets, row):
    feature_rows = extract_feature_rows_from_widgets(widgets)
    if feature_rows:
        count = count_features_from_rows(feature_rows)
        return str(count), "counted feature rows from Text63 feature table widgets"

    loa_feature_rows = extract_loa_feature_rows_from_text(text)
    if loa_feature_rows:
        count = sum(int(feature_row["observed_count"]) for feature_row in loa_feature_rows)
        return str(count), "counted fixed-column rows from legacy LOA Section 10 Feature Data table"

    no_feature_patterns = [
        r"\bno features were identified\b",
        r"\bno features identified\b",
        r"\bno cultural features were identified\b",
        r"\bno features were observed\b",
        r"\bnone identified\b",
    ]
    for pattern in no_feature_patterns:
        if re.search(pattern, text, flags=re.IGNORECASE):
            return "0", f"strong text evidence: {pattern}"

    explicit_patterns = [
        r"\bNumber\s+of\s+Features\s*[:#]?\s*(\d+)\b",
        r"\bNo\.?\s+of\s+Features\s*[:#]?\s*(\d+)\b",
        r"\bTotal\s+Features\s*[:#]?\s*(\d+)\b",
    ]
    for pattern in explicit_patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1), f"explicit feature count: {pattern}"

    context_parts = []
    for page_no in range(1, MAX_PAGES_PER_PDF + 1):
        page_text = get_page_text(text, page_no)
        if not page_text:
            continue
        lower = page_text.lower()
        if "feature data" in lower or "feature type" in lower or "feature remarks" in lower:
            context_parts.append(page_text)
    context_text = "\n".join(context_parts)

    if context_text:
        # Feature-table rows with observed counts.
        total = 0
        row_patterns = [
            r"^\s*_?hearth\b[^\n\r]*?\b(\d+)\b",
            r"^\s*_?hearth/?room\??\b[^\n\r]*?\b(\d+)\b",
            r"^\s*_?wall\s+segment\b[^\n\r]*?\b(\d+)\b",
            r"^\s*_?FCR\s+scatters?\b[^\n\r]*?\b(\d+)\b",
            r"^\s*FCR\s+and\s+slight\s+stain\b[^\n\r]*?\b(\d+)\b",
            r"^\s*Charcoal\s+stain\b[^\n\r]*?\b(\d+)\b",
        ]
        for line in context_text.splitlines():
            for pattern in row_patterns:
                m = re.search(pattern, line, flags=re.IGNORECASE)
                if m:
                    n = int(m.group(1))
                    if 1 <= n <= 50:
                        total += n
                    break
        if total > 0:
            return str(total), "counted observed counts from Feature Data text rows"

        # Narrative/table statement: one feature observed.
        if re.search(r"\bone feature\b|No\.\s*Observed\s*[:\-]?\s*1\b", context_text, flags=re.IGNORECASE):
            return "1", "Feature Data/narrative indicates one feature"

    # Multi-line Feature Data tables where feature type and observed count are on following lines.
    if context_text:
        multiline_patterns = [
            (r"_hearth\s+([0-9]+)", 1),
            (r"_hearthiroom\?\s+([0-9]+)", 1),
            (r"_wall\s+segment\s+([0-9]+)", 1),
            (r"_FCR\s+scatters\s+([0-9]+)", 1),
        ]
        total = 0
        for pattern, group_id in multiline_patterns:
            m = re.search(pattern, context_text, flags=re.IGNORECASE)
            if m:
                n = int(m.group(group_id))
                if 1 <= n <= 50:
                    total += n
        if total > 0:
            return str(total), "counted multiline Feature Data rows"

    if re.search(r"\bone feature\b", text, flags=re.IGNORECASE):
        return "1", "narrative states one feature"

    return "", ""

def extract_site_components(text, widgets, row):
    values = []
    evidence_parts = []

    def add_component(raw_value, evidence):
        normalized = normalize_site_component(raw_value)
        if normalized and normalized not in values:
            values.append(normalized)
            evidence_parts.append(evidence)

    # 1) Explicit Site/Component Type text is the clean-sheet value we want.
    contexts = []
    for page_no in range(1, MAX_PAGES_PER_PDF + 1):
        page_text = get_page_text(text, page_no)
        if not page_text:
            continue
        lower = page_text.lower()
        if "site/component type" in lower or "component type" in lower or "cultural/temporal" in lower:
            contexts.append(page_text)
    context_text = "\n".join(contexts) or text

    # Checked option format, e.g. "[x]Artifact Scatter with Features".
    for match in re.finditer(
        r"Site/Component\s+Type[\s\S]{0,450}?\[[xX]\]\s*"
        r"(Simple\s+Feature\(s\)|Artifact\s+Scatter\s+with\s+Features|Artifact\s+Scatter|Single\s+Residence|Multiple\s+Residence|Residential\s+Complex/Community|Industrial|Military|Ranching/Agricultural|Transportation/Communication)",
        context_text,
        flags=re.IGNORECASE,
    ):
        add_component(match.group(1), "checked Site/Component Type option in Section 9 text")

    # Collect every checked option in the Section 9 block.  The older text
    # layer can contain more than one checked type, and a regex anchored only
    # to the heading captures the first one but silently loses later checks.
    for section_match in re.finditer(
        r"Site/Component\s+Type[\s\S]{0,650}?(?=\b(?:Remarks|Associated\s+Phase|10\.\s*FEATURE\s+DATA)\b)",
        context_text,
        flags=re.IGNORECASE,
    ):
        for checked_value in re.findall(
            r"\[\s*[xX]\s*\]\s*"
            r"(Simple\s+Feature\(s\)|Artifact\s+Scatter\s+with\s+Features|Artifact\s+Scatter|Single\s+Residence|Multiple\s+Residence|Residential\s+Complex/Community|Industrial|Military|Ranching/Agricultural|Agricultural|Transportation/Communication)",
            section_match.group(0),
            flags=re.IGNORECASE,
        ):
            add_component(checked_value, "checked Site/Component Type option in legacy Section 9 text")

    # Add the actual feature types from the spatially reconstructed legacy
    # Section 10 table.  This captures rows such as Midden, Field House, and
    # Agricultural Field without depending on the OCR reading order.
    for feature_row in extract_loa_feature_rows_from_text(text):
        add_component(
            feature_row["feature_type"],
            f"legacy LOA Section 10 feature row on page {feature_row['page']}",
        )

    # Same-line simple format, e.g. "Site/Component Type: Artifact scatter with features".
    for pattern in [
        r"\bSite/Component\s+Type\s*[:\-]\s*([^\n\r]+)",
        r"\bComponent\s+Type\s*[:\-]\s*([^\n\r]+)",
        r"\bType\s+of\s+Site\s*[:\-]\s*([^\n\r]+)",
    ]:
        for match in re.finditer(pattern, context_text, flags=re.IGNORECASE):
            candidate = re.split(
                r"\b(?:Remarks|Associated\s+Phase|Feature\s+Data|Component\s+#|10\.)\b",
                match.group(1),
                maxsplit=1,
                flags=re.IGNORECASE,
            )[0]
            add_component(candidate, f"direct component line: {pattern}")

    # 2) Phase 2C legacy scanned/handwritten form fallback.
    # This reads OCR-appended text conservatively. It is designed for forms like
    # Southern Methodist University site survey forms where useful information is
    # in Site Description / Temporal-Functional Placement rather than modern fields.
    legacy_contexts = []
    for page_no in range(1, MAX_PAGES_PER_PDF + 1):
        page_text = get_page_text(text, page_no)
        if not page_text:
            continue
        lower = page_text.lower()
        if any(term in lower for term in [
            "site description",
            "temporal-functional",
            "fieldhouse",
            "field house",
            "room debris",
            "lithic debris",
            "sherd",
            "mano",
            "metate",
            "pithouse",
            "pit house",
        ]):
            legacy_contexts.append(page_text)

    # OCR text uses OCR page markers, not normal page markers.
    if "--- OCR PAGE" in text:
        for chunk in re.split(r"--- OCR PAGE \d+ ---", text):
            lower = chunk.lower()
            if any(term in lower for term in [
                "site description",
                "temporal-functional",
                "fieldhouse",
                "field house",
                "room debris",
                "lithic debris",
                "sherd",
                "mano",
                "metate",
                "pithouse",
                "pit house",
            ]):
                legacy_contexts.append(chunk)

    legacy_text = "\n".join(legacy_contexts)
    legacy_lower = legacy_text.lower()

    if legacy_text:
        legacy_terms = [
            ("field unit", "Field Unit"),
            ("rooms", "Room Debris"),
            ("probable rooms", "Room Debris"),
            ("pottery", "Artifact Scatter"),
            ("fieldhouse", "Field House"),
            ("field house", "Field House"),
            ("field-house", "Field House"),
            ("room debris", "Room Debris"),
            ("room rubble", "Room Debris"),
            ("room block", "Roomblock"),
            ("roomblock", "Roomblock"),
            ("pithouse", "Pithouse"),
            ("pit house", "Pithouse"),
            ("lithic debris", "Artifact Scatter"),
            ("lithic scatter", "Artifact Scatter"),
            ("sherd scatter", "Artifact Scatter"),
            ("ceramic scatter", "Artifact Scatter"),
            ("pottery scatter", "Artifact Scatter"),
        ]

        for term, label in legacy_terms:
            if term in legacy_lower and label not in values:
                values.append(label)
                evidence_parts.append(f"Phase 2C legacy OCR/text term: {term}")

        # If the legacy text mentions sherds/lithics/manos but not a formal scatter phrase,
        # Artifact Scatter is still a conservative component.
        if "Artifact Scatter" not in values:
            if re.search(r"\b(sherd|sherds|lithic|lithics|mano|metate|debitage|pottery)\b", legacy_lower):
                values.append("Artifact Scatter")
                evidence_parts.append("Phase 2C legacy OCR/text artifact terms")

    if values:
        return "; ".join(values), "; ".join(unique_preserve_order(evidence_parts))

    # 3) Last-resort feature-table fallback.
    feature_rows = extract_feature_rows_from_widgets(widgets)
    for feature_row in feature_rows:
        feature_type = clean_component_candidate(feature_row.get("feature_type"))
        if feature_type and feature_type not in values:
            values.append(feature_type)
            evidence_parts.append("feature type from Text63 feature table widgets")

    if values:
        return "; ".join(values), "; ".join(unique_preserve_order(evidence_parts))

    return "", ""

def extract_data_entry_comments(text, widgets, row):
    # Final-submission comments should be conservative.
    # We do not create comments unless we have a clear automated reason.
    return "", ""

def extract_la_no(text, widgets, row):
    site_id = normalize_site_id(row.get("Site ID"))
    match = re.fullmatch(r"LA(\d+)", site_id)
    if match:
        return match.group(1), "site ID from activity_index.xlsx"

    value, evidence = get_widget_value(widgets, MODERN_LA_WIDGETS["LA No."])
    value = digits_only(value)
    if value:
        return value, evidence

    patterns = [
        r"\bLA\s*(?:Number|No\.?|#)\s*[:#]?\s*(?:LA\s*)?(\d+)\b",
        r"\bRe\s+LA\s*#?s?\.?\s*(\d+)\b",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return match.group(1), f"regex match: {pattern}"

    return "", ""


def extract_site_name(text, widgets, row):
    # Modern form: Text2 is Site Name(s). Text7 is owner and is intentionally not used.
    value, evidence = get_widget_value(widgets, MODERN_LA_WIDGETS["Site Name(s)"])
    candidate = clean_site_name_candidate(value)
    if candidate:
        return candidate, evidence

    # Strict page-1-only, line-oriented fallback.
    # If the Site Name(s) line is blank, do not cross into the next label.
    page1 = get_page_text(text, 1) or text

    for raw_line in page1.splitlines():
        line = clean_text(raw_line)
        if not line:
            continue

        # Modern label: Site Name(s): <value>
        match = re.search(
            r"\bSite\s+Name\s*\(\s*s\s*\)\s*[:\-]?\s*(.*)$",
            line,
            flags=re.IGNORECASE,
        )
        if match:
            candidate = match.group(1)
            candidate = re.split(
                r"\b(?:Other\s+Site\s+Number|Agency\s+Assigning|Current\s+Site\s+Owner|Site\s+Type|Occupation\s+Type|LA\s+Number|Site\s+Update)\b",
                candidate,
                maxsplit=1,
                flags=re.IGNORECASE,
            )[0]
            candidate = clean_site_name_candidate(candidate)
            if candidate:
                return candidate, "page 1 same-line Site Name(s)"
            continue

        # Older label: Site Name: <value>. This intentionally does not match Site Name(s).
        match = re.search(
            r"\bSite\s+Name(?!\s*\()\s*[:\-]+\s*(.*)$",
            line,
            flags=re.IGNORECASE,
        )
        if match:
            candidate = match.group(1)
            candidate = re.split(
                r"\b(?:Other\s+Inst\.?|I\.O\.|Other\s+Site\s+Number|Agency\s+Assigning|UTM|Legal\s+Desc|Owner|Address)\b",
                candidate,
                maxsplit=1,
                flags=re.IGNORECASE,
            )[0]
            candidate = clean_site_name_candidate(candidate)
            if candidate:
                return candidate, "page 1 same-line Site Name"
            continue

        # Some State Register/property forms use this label.
        match = re.search(
            r"\bName\s+of\s+Property\s*[:\-]+\s*(.*)$",
            line,
            flags=re.IGNORECASE,
        )
        if match:
            candidate = clean_site_name_candidate(match.group(1))
            if candidate:
                return candidate, "page 1 same-line Name of Property"
            continue

    # Conservative same-line fallback. No DOTALL; do not cross line breaks.
    patterns = [
        (r"\bSite\s+Name(?!\s*\()\s*[:\-]+\s*([^\n\r]+)", "Site Name"),
        (r"\bName\s+of\s+Property\s*[:\-]+\s*([^\n\r]+)", "Name of Property"),
    ]
    for pattern, label in patterns:
        match = re.search(pattern, page1, flags=re.IGNORECASE)
        if not match:
            continue
        candidate = clean_site_name_candidate(match.group(1))
        if candidate:
            return candidate, f"page 1 conservative regex {label}: {pattern}"
    
    # Phase 2C legacy SMU fallback:
    # Southern Methodist University forms often have a NAME line with the value
    # on the same visual form row, sometimes captured imperfectly by OCR.
    legacy_match = re.search(
        r"\bNAME\s*[:\-]?\s*([A-Z][A-Za-z0-9'’\-/ ]{2,80}?)(?:\s+FIELD\s+NO\.|\n|$)",
        page1,
        flags=re.IGNORECASE,
    )
    if legacy_match:
        candidate = clean_site_name_candidate(legacy_match.group(1))
        if candidate:
            return candidate, "Phase 2C legacy SMU NAME line"

    return "", ""


def extract_other_site_number(text, widgets, row):
    values = []

    # Modern form widgets only. Do not use broad generic Field Number from every page.
    for raw_value, evidence in get_all_widget_values(widgets, MODERN_LA_WIDGETS["Alternate Site Number(s) / Field Number(s)"]):
        candidate = clean_other_site_candidate(raw_value, row)
        if candidate:
            values.append((candidate, evidence))

    # Strict page-1-only regex. This prevents repeated page headers like
    # "LA Number: Field Number:" from capturing section headings.
    page1 = get_page_text(text, 1) or text
    patterns = [
        (r"\bSITE\s+NO\.?\s*[:\-]?\s*(X?\s*29\s*SF\s*[0-9O]{1,3}|29\s*SF\s*[0-9O]{1,3}|[A-Z]?\d{1,3}\s*SF\s*[0-9O]{1,3})", "legacy SMU Site No. label"),
        (r"Other\s+Site\s+Number\(s\)\s*[:\-]?\s*(.+?)(?:\s+Agency\s+Assigning|\n|$)", "Other Site Number(s)"),
        (r"Field\s+Site\s+Number\s*[:\-]?\s*(.+?)(?:\s+Site\s+Marker|\n|$)", "Field Site Number"),
        (r"Field\s+Identif\.?\s*#?\s*[:\-]?\s*(.+?)(?:\n|$)", "Field Identification Number"),
    ]

    for pattern, label in patterns:
        for match in re.finditer(pattern, page1, flags=re.IGNORECASE | re.DOTALL):
            candidate = clean_other_site_candidate(match.group(1), row)
            if candidate:
                values.append((candidate, f"page 1 regex {label}"))

    # Phase 2C generalized table/concordance fallback.
    # If the current LA number appears near an SF number in any table row,
    # use that as the field/site number.
    la_number = get_la_number_from_site_id(row)
    if la_number:
        all_lines = [clean_text(line) for line in text.splitlines() if clean_text(line)]
        windows = []

        for idx, line in enumerate(all_lines):
            windows.append(line)

            if idx + 1 < len(all_lines):
                windows.append(line + " " + all_lines[idx + 1])

            if idx + 2 < len(all_lines):
                windows.append(line + " " + all_lines[idx + 1] + " " + all_lines[idx + 2])

        for window in windows:
            if not re.search(rf"\b(?:LA\s*)?0*{re.escape(la_number)}\b", window, flags=re.IGNORECASE):
                continue

            match = re.search(r"\bX?\s*29\s*SF\s*([0-9O]{1,3})\b|\bSF\s*([0-9O]{1,3})\b", window, flags=re.IGNORECASE)
            if match:
                sf_num = match.group(1) or match.group(2)
                sf_num = sf_num.upper().replace("O", "0")
                if sf_num.isdigit():
                    values.append((f"X29SF{int(sf_num)}", "Phase 2C coordinate/concordance table row matched current LA number"))
                    break
            
    # Normalize legacy field numbers like:
    # X 29 SF 30, X29SF30, 29SF30, 29 SF 30.
    # Also tolerate common OCR O/0 confusion in the final number.
    normalized_values = []

    for value, evidence in values:
        raw = clean_text(value).upper()
        compact = re.sub(r"\s+", "", raw).replace("O", "0")

        match = re.search(r"X?29SF(\d{1,3})", compact)
        if match:
            value = f"X29SF{int(match.group(1))}"

        normalized_values.append((value, evidence))

    values = normalized_values
    values = normalized_values

    unique_values = []
    evidence_parts = []
    for value, evidence in values:
        if value not in unique_values:
            unique_values.append(value)
            evidence_parts.append(evidence)

    if unique_values:
        return "; ".join(unique_values), "; ".join(evidence_parts)
    return "", ""


def extract_recording_year(text, widgets, row):
    value, evidence = get_widget_value(widgets, MODERN_LA_WIDGETS["Last Recording Year"])
    value = clean_text(value)
    if is_valid_year(value):
        return value, evidence

    page1 = get_page_text(text, 1) or text

    # Legacy LOA forms commonly contain handwritten numeric dates with mixed
    # separators and stray apostrophes, e.g. '25-3-94 or 24/3-94.
    match = re.search(
        r"Recording\s+Date[\s\S]{0,80}?\b(\d{1,2})\s*[-/]\s*(\d{1,2})\s*[-/]\s*(\d{2,4})\b",
        page1,
        flags=re.IGNORECASE,
    )
    if match:
        year = match.group(3)
        if len(year) == 2:
            yy = int(year)
            year = str(2000 + yy if yy <= 30 else 1900 + yy)
        if is_valid_year(year):
            return year, "mixed-separator numeric year found near Recording Date on page 1"

    # Four-digit year near Recording Date.
    match = re.search(
        r"Recording\s+Date[\s\S]{0,250}?\b((?:18|19|20)\d{2})\b",
        page1,
        flags=re.IGNORECASE,
    )
    if match:
        return match.group(1), "year found near Recording Date on page 1"

    match = re.search(
    r"Recording\s+Date[\s\S]{0,120}?\b\d{1,2}\s+[A-Za-z]{3,9}\s+(\d{2})\b",
    page1,
    flags=re.IGNORECASE,
    )
    if match:
        yy = int(match.group(1))
        year = 1900 + yy if yy >= 50 else 2000 + yy
        return str(year), "2-digit year found near Recording Date on page 1"

    # Two-digit year near Recording Date: 2 July 13, 6/17/98, 09SEP1996 etc.
    date_patterns = [
        r"Recording\s+Date[^\n\r:]*[:\s]\s*\d{1,2}\s+[A-Za-z]{3,9}\s+(\d{2})(?!\d)",
        r"Recording\s+Date[^\n\r:]*[:\s]\s*\d{1,2}[-/](?:\d{1,2}|[A-Za-z]{3,9})[-/](\d{2})\b",
        r"Recording\s+Date[^\n\r:]*[:\s]\s*\d{1,2}\s*[A-Za-z]{3}\s*(\d{4})\b",
    ]
    for pattern in date_patterns:
        match = re.search(pattern, page1, flags=re.IGNORECASE)
        if match:
            yy = match.group(1)
            if len(yy) == 4 and is_valid_year(yy):
                return yy, "year found near Recording Date on page 1"
            year = int(yy)
            # LA forms in this batch use 1990s or 2010s. Pivot keeps 13 as 2013 and 98 as 1998.
            full_year = 2000 + year if year <= 30 else 1900 + year
            if is_valid_year(str(full_year)):
                return str(full_year), "two-digit year found near Recording Date on page 1"

    match = re.search(
        r"(?:Field\s+Recorder|Lab\s+Recorder)[\s\S]{0,120}?Date\s*[:]?\s*(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})",
        text,
        flags=re.IGNORECASE,
    )
    if match:
        year = match.group(3)
        if len(year) == 2:
            yy = int(year)
            year = str(2000 + yy if yy <= 30 else 1900 + yy)
        if is_valid_year(year):
            return year, "date near Field Recorder/Lab Recorder"

    # Phase 2C legacy SMU forms often use a simple DATE field, e.g. DATE 5/2/74.
    legacy_date_match = re.search(
        r"\bDATE\s*[:\-]?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})\b",
        page1,
        flags=re.IGNORECASE,
    )
    if legacy_date_match:
        year = legacy_date_match.group(3)
        if len(year) == 2:
            yy = int(year)
            year = str(2000 + yy if yy <= 30 else 1900 + yy)
        if is_valid_year(year):
            return year, "Phase 2C legacy SMU DATE field"


    return "", ""

def extract_nrhp_eligibility(text, widgets, row):
    # Modern LA form checkbox mapping on page 2.
    for widget in widgets:
        if not is_checked_widget(widget):
            continue

        if widget["page"] == 2 and 268 <= widget["y0"] <= 286:
            if 220 <= widget["x0"] < 315:
                return "Eligible", f"checked National Register/NRHP eligibility box on page {widget['page']}"
            if 315 <= widget["x0"] < 430:
                return "Not Eligible", f"checked National Register/NRHP not eligible box on page {widget['page']}"
            if 430 <= widget["x0"] < 520:
                return "Undetermined", f"checked National Register/NRHP not sure box on page {widget['page']}"

    clean = clean_text(text)
    recommendation_scope = re.split(
        r"\bSHPO\s+CONSULTATIONS\b|\bSHPO\s+(?:NR\s+)?Determination\b",
        clean,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    lower = recommendation_scope.lower()

    # Checked text near National Register Eligibility is highest-confidence for parsed PDFs.
    for match in re.finditer(
        r"National\s+Register\s+Eligibility[\s\S]{0,220}?\[[xX]\]\s*(eligible|not\s+eligible|not\s+sure)",
        recommendation_scope,
        flags=re.IGNORECASE,
    ):
        value = match.group(1).lower()
        if "not sure" in value:
            return "Undetermined", "checked text near National Register Eligibility"
        if "not eligible" in value:
            return "Not Eligible", "checked text near National Register Eligibility"
        return "Eligible", "checked text near National Register Eligibility"

    # Same-line label values only when they do not include a full list of all options.
    label_patterns = [
        r"National\s+Register\s+Eligibility\s*[:\-]?\s*([^\n\r]+)",
        r"NRHP\s+Eligibility\s*[:\-]?\s*([^\n\r]+)",
    ]
    for pattern in label_patterns:
        for match in re.finditer(pattern, recommendation_scope, flags=re.IGNORECASE):
            value = match.group(1).lower()
            value = re.split(r"\b(?:Applicable\s+Criteria|Criteria|Basis\s+for\s+Recommendation)\b", value, maxsplit=1, flags=re.IGNORECASE)[0]
            # Skip printed option lists without a checked marker.
            if "eligible" in value and "not eligible" in value and "not sure" in value and "[x]" not in value:
                continue
            if re.search(r"not\s+sure|not\s+determined|undetermined", value):
                return "Undetermined", f"label-specific NRHP eligibility text: {pattern}"
            if re.search(r"not\s+eligible|ineligible", value):
                return "Not Eligible", f"label-specific NRHP eligibility text: {pattern}"
            if re.search(r"\beligible\b", value):
                return "Eligible", f"label-specific NRHP eligibility text: {pattern}"

    # Section 5 SHPO Consultation is intentionally not a fallback for the
    # workbook's National Register recommendation field.  A marked Section 4
    # recommendation controls even when SHPO later records a different value.
    # Image-only Section 4 marks are handled by verified source transcriptions.
    # Strong narrative evidence.
    not_eligible_patterns = [
        r"\b(?:recommend(?:s|ed)?|determined|is|was|remains|considered|appears)\s+(?:that\s+)?(?:la\s*\d+\s+)?(?:is\s+|as\s+)?not\s+eligible\b",
        r"\bnot\s+eligible\s+for\s+listing\b",
        r"\bineligible\s+for\s+listing\b",
    ]
    for pattern in not_eligible_patterns:
        if re.search(pattern, lower, flags=re.IGNORECASE):
            return "Not Eligible", f"strong text evidence: {pattern}"

    eligible_patterns = [
        r"\b(?:recommend(?:s|ed)?|determined|is|was|remains|considered|appears)\s+(?:that\s+)?(?:la\s*\d+\s+)?(?:is\s+|as\s+)?(?:eligible|potentially eligible)\b",
        r"\beligible\s+for\s+listing\s+on\s+(?:the\s+)?(?:nrhp|national register)\b",
        r"\beligible\s+to\s+the\s+(?:nrhp|national register)\b",
    ]
    for pattern in eligible_patterns:
        if re.search(pattern, lower, flags=re.IGNORECASE):
            return "Eligible", f"strong text evidence: {pattern}"
    
    # NMCRIS report exports sometimes use one-letter eligibility codes.
    # Example: "N.R. Eligible: U" means undetermined, not Eligible.
    match = re.search(r"\bN\.?\s*R\.?\s*Eligible\s*:\s*([A-Z])\b", recommendation_scope, flags=re.IGNORECASE)
    if match:
        code = match.group(1).upper()
        if code == "Y":
            return "Eligible", "NMCRIS N.R. Eligible code Y"
        if code == "N":
            return "Not Eligible", "NMCRIS N.R. Eligible code N"
        if code == "U":
            return "Undetermined", "NMCRIS N.R. Eligible code U"

    return "", ""

def extract_eligibility_criteria(text, widgets, row):
    criteria = []
    evidence_parts = []

    # Modern LA form checkbox mapping on page 2.
    for widget in widgets:
        if not is_checked_widget(widget):
            continue

        if widget["page"] == 2 and 286 <= widget["y0"] <= 318:
            letter = ""

            if widget["y0"] < 300:
                letter = "A" if widget["x0"] < 250 else "C"
            else:
                letter = "B" if widget["x0"] < 250 else "D"

            if letter and letter not in criteria:
                criteria.append(letter)
                evidence_parts.append(f"checked Criterion {letter} box on page {widget['page']}")

    if set(criteria) == {"A", "B", "C", "D"}:
        criteria = []
        evidence_parts = []

    if criteria:
        criteria.sort(key="ABCD".index)
        return ", ".join(criteria), "; ".join(evidence_parts)

    clean = clean_text(text)
    recommendation_scope = re.split(
        r"\bSHPO\s+CONSULTATIONS\b|\bSHPO\s+(?:NR\s+)?Determination\b",
        clean,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]

    # Parsed checkbox text, e.g. "Applicable Criteria: [ ] a [ ] b [ ] c [x] d".
    for match in re.finditer(r"Applicable\s+Criteria[\s\S]{0,180}", recommendation_scope, flags=re.IGNORECASE):
        context = match.group(0)
        for box, letter in re.findall(r"\[\s*([xX])\s*\]\s*(?:criterion\s*)?([a-dA-D])\b", context):
            letter = letter.upper()
            if letter not in criteria:
                criteria.append(letter)
                evidence_parts.append(f"checked Criterion {letter} in parsed Applicable Criteria text")
        # A scanned bracket can lose its opening stroke in the embedded text,
        # producing `X]criterion b`.  Treat that as a checked box, while still
        # requiring the marker to occur inside the Applicable Criteria block.
        for letter in re.findall(r"\b[xX]\s*\]\s*(?:criterion\s*)?([a-dA-D])\b", context):
            letter = letter.upper()
            if letter not in criteria:
                criteria.append(letter)
                evidence_parts.append(f"checked Criterion {letter} in damaged-bracket Applicable Criteria text")
        # Some OCR variants omit brackets around the checked letter but still show x before d.
        for letter in re.findall(r"\b[xX]\s*(?:criterion\s*)?([a-dA-D])\b", context):
            letter = letter.upper()
            if letter not in criteria:
                criteria.append(letter)
                evidence_parts.append(f"checked Criterion {letter} in parsed Applicable Criteria text")

    if criteria:
        criteria.sort(key="ABCD".index)
        return ", ".join(criteria), "; ".join(unique_preserve_order(evidence_parts))

    # Strong narrative evidence only.
    narrative_patterns = [
        r"\bunder\s+(?:NRHP\s+|National\s+Register\s+)?Criteri(?:on|a|an)\s+([A-D])\b",
        r"\beligible\s+(?:for\s+listing\s+)?(?:under|pursuant\s+to)\s+(?:NRHP\s+|National\s+Register\s+)?Criteri(?:on|a|an)\s+([A-D])\b",
        r"\bCriterion\s+([A-D])\s+for\s+its\b",
    ]

    lower_text = recommendation_scope.lower()
    for pattern in narrative_patterns:
        for match in re.finditer(pattern, recommendation_scope, flags=re.IGNORECASE):
            start = max(0, match.start() - 80)
            end = min(len(recommendation_scope), match.end() + 80)
            context = lower_text[start:end]
            if "applicable criteria" in context and "under criterion" not in context:
                continue
            letter = match.group(1).upper()
            if letter not in criteria:
                criteria.append(letter)
                evidence_parts.append(f"strong narrative Criterion {letter} evidence")

    if criteria:
        criteria.sort(key="ABCD".index)
        return ", ".join(criteria), "; ".join(unique_preserve_order(evidence_parts))

    return "", ""

def extract_utm_zone(text, widgets, row):
    value, evidence = get_widget_value(widgets, MODERN_LA_WIDGETS["UTM_Zone"])
    value = digits_only(value)
    if is_valid_utm_zone(value):
        return value, evidence

    for zone, easting, northing, evidence in find_utm_triplet_candidates(text):
        if is_valid_utm_zone(zone) and is_valid_easting(easting) and is_valid_northing(northing):
            return zone, evidence
        
    zone, easting, northing, evidence = find_la_coordinate_row_for_site(text, row)
    if zone:
        return zone, evidence

    return "", ""


def extract_utm_easting(text, widgets, row):
    value, evidence = get_widget_value(widgets, MODERN_LA_WIDGETS["UTM_Easting"])
    value = digits_only(value)
    if is_valid_easting(value):
        return value, evidence

    for zone, easting, northing, evidence in find_utm_triplet_candidates(text):
        if is_valid_utm_zone(zone) and is_valid_easting(easting) and is_valid_northing(northing):
            return easting, evidence

    zone, easting, northing, evidence = find_la_coordinate_row_for_site(text, row)
    if easting:
        return easting, evidence
    
    return "", ""


def extract_utm_northing(text, widgets, row):
    value, evidence = get_widget_value(widgets, MODERN_LA_WIDGETS["UTM_Northing"])
    value = digits_only(value)
    if is_valid_northing(value):
        return value, evidence

    for zone, easting, northing, evidence in find_utm_triplet_candidates(text):
        if is_valid_utm_zone(zone) and is_valid_easting(easting) and is_valid_northing(northing):
            return northing, evidence

    zone, easting, northing, evidence = find_la_coordinate_row_for_site(text, row)
    if northing:
        return northing, evidence

    return "", ""

def parse_date_token(token, default_era="AD"):
    token = clean_text(token).upper()

    if not token:
        return None

    if "PRESENT" in token:
        return PRESENT_END_YEAR

    era = default_era

    if re.search(r"\bB\.?C\.?E?\b|\bBC\b|\bBCE\b", token):
        era = "BC"
    elif re.search(r"\bA\.?D\.?\b|\bAD\b|\bCE\b", token):
        era = "AD"

    match = re.search(r"\d{3,5}", token.replace(",", ""))

    if not match:
        return None

    year = int(match.group(0))

    if year == 0:
        year = 1

    if era == "BC":
        return -year

    return year


def format_estimated_range(start, end):
    if start is None or end is None:
        return ""

    try:
        start = int(start)
        end = int(end)
    except Exception:
        return ""

    if start < 0 and end < 0:
        return f"{abs(start)} BC - {abs(end)} BC"

    if start < 0 <= end:
        return f"{abs(start)} BC - {end} AD"

    return f"AD {start} - {end}"


def valid_date_year(year):
    if year is None:
        return False

    try:
        year = int(year)
    except Exception:
        return False

    if year < 0:
        return MIN_REASONABLE_BC_YEAR <= year <= -1

    return MIN_REASONABLE_AD_YEAR <= year <= MAX_REASONABLE_AD_YEAR


def add_date_range(ranges, start, end, evidence):
    if not valid_date_year(start) or not valid_date_year(end):
        return

    start = int(start)
    end = int(end)

    if start > end:
        start, end = end, start

    estimated = format_estimated_range(start, end)

    if not estimated:
        return

    key = (start, end, estimated)

    existing_keys = {
        (item["start"], item["end"], item["estimated"])
        for item in ranges
    }

    if key in existing_keys:
        return

    ranges.append({
        "start": start,
        "end": end,
        "estimated": estimated,
        "evidence": evidence,
    })


def parse_date_ranges_from_value(value, evidence="date text"):
    value = clean_text(value)
    ranges = []

    if not value:
        return ranges

    normalized = value.replace("A.D.", "AD").replace("B.C.", "BC")
    normalized = normalized.replace("–", "-").replace("—", "-")

    has_date_context = bool(
        re.search(
            r"\bAD\b|\bBC\b|BCE|present|period|occupation|date|classic|coalition|pueblo|archaic|prehistoric|historic",
            normalized,
            flags=re.IGNORECASE,
        )
    )

    if not has_date_context:
        return ranges

    range_pattern = re.compile(
        r"(?P<start_era>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?\s*"
        r"(?P<start>\d{3,5})\s*"
        r"(?P<start_era_after>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?\s*"
        r"(?:-|to|through)\s*"
        r"(?P<end_era>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?\s*"
        r"(?P<end>\d{3,5}|present)\s*"
        r"(?P<end_era_after>\bA\.?D\.?\b|\bAD\b|\bB\.?C\.?\b|\bBC\b|\bBCE\b)?",
        flags=re.IGNORECASE,
    )

    for match in range_pattern.finditer(normalized):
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

        start = parse_date_token(start_text, default_era="AD")
        end = parse_date_token(end_text, default_era="AD")

        add_date_range(ranges, start, end, evidence)

    if not ranges:
        has_explicit_era = bool(
            re.search(r"\bAD\b|A\.D\.|\bBC\b|B\.C\.|BCE", normalized, flags=re.IGNORECASE)
        )

        nums = re.findall(r"\d{3,5}|\bpresent\b", normalized, flags=re.IGNORECASE)

        if len(nums) >= 2 and len(normalized) <= 100 and (
            has_explicit_era or "date" in normalized.lower() or "period" in normalized.lower()
        ):
            default_era = "AD"

            if re.search(r"\bBC\b|B\.C\.|BCE", normalized, flags=re.IGNORECASE):
                default_era = "BC"

            start = parse_date_token(nums[0], default_era=default_era)
            end = parse_date_token(nums[1], default_era=default_era)

            add_date_range(ranges, start, end, evidence)

    return ranges

def collect_component_date_ranges(text, widgets):
    ranges = []

    widget_by_name = defaultdict(list)
    for widget in widgets:
        widget_by_name[widget["field_name"]].append(widget)

    def widget_text(name):
        for widget in widget_by_name.get(name, []):
            value = clean_text(widget.get("field_value"))
            if value and value.lower() not in {"off", "no", "none"}:
                return value, f"form field {name} on page {widget['page']}"
        return "", ""

    # Modern LA form Component #1.
    start1, evidence_start1 = widget_text("Text46")
    end1, evidence_end1 = widget_text("Text47")
    if start1 and end1:
        start = parse_date_token(start1, default_era="AD")
        end = parse_date_token(end1, default_era="AD")
        add_date_range(ranges, start, end, f"{evidence_start1}; {evidence_end1}")

    value59, evidence59 = widget_text("Text59")
    if value59:
        for item in parse_date_ranges_from_value(value59, evidence59):
            add_date_range(ranges, item["start"], item["end"], item["evidence"])

    # Section 9 / Cultural Temporal text fallback.
    cultural_contexts = []
    for page_no in range(1, MAX_PAGES_PER_PDF + 1):
        page_text = get_page_text(text, page_no)
        if not page_text:
            continue
        lower = page_text.lower()
        if any(term in lower for term in [
            "cultural/temporal", "temporal component", "period of occupation",
            "begin date", "end date", "earliest period", "latest period",
            "best date", "mean date",
        ]):
            cultural_contexts.append(page_text)
    context_text = "\n".join(cultural_contexts)

    if context_text:
        # Normal range parser first.
        for item in parse_date_ranges_from_value(context_text, "cultural/temporal text fallback"):
            add_date_range(ranges, item["start"], item["end"], item["evidence"])

        # Table-like forms: Begin Date and End Date labels.
        for match in re.finditer(
            r"Earliest\s+Period\s*[:\-]?\s*[^\n\r]{0,160}?Begin\s+Date\s*[:\-]?\s*(?:AD\s*)?(\d{3,4})[\s\S]{0,260}?End\s+Date\s*[:\-]?\s*(?:AD\s*)?(\d{3,4})",
            context_text,
            flags=re.IGNORECASE,
        ):
            add_date_range(ranges, int(match.group(1)), int(match.group(2)), "Begin/End Date labels in Section 9 text")

        # Compact table rows: "Earliest Period: Pueblo IV AD 1350 1500".
        for match in re.finditer(
            r"Earliest\s+Period\s*[:\-]?\s*[^\n\r]{0,80}?\bAD\s*(\d{3,4})\s+(\d{3,4})\b",
            context_text,
            flags=re.IGNORECASE,
        ):
            add_date_range(ranges, int(match.group(1)), int(match.group(2)), "compact AD date row in Section 9 text")

        # Compact no-era row used by some TRC forms: "Developmental 900 1600".
        for match in re.finditer(
            r"Earliest\s+Period\s*[:\-]?\s*[A-Za-z /-]{3,60}?\s+(\d{3,4})\s+(\d{3,4})(?=\s|\n|\r)",
            context_text,
            flags=re.IGNORECASE,
        ):
            add_date_range(ranges, int(match.group(1)), int(match.group(2)), "compact numeric date row in Section 9 text")


        # Split period/date row with earliest and latest values.
        for match in re.finditer(
            r"Earliest\s+Period\s*[:\-]?\s*[^\n\r]{0,80}?\n\s*AD\s*(\d{3,4})[\s\S]{0,120}?Latest\s+Period\s*[:\-]?\s*\n?\s*(\d{3,4})",
            context_text,
            flags=re.IGNORECASE,
        ):
            add_date_range(ranges, int(match.group(1)), int(match.group(2)), "split AD date row in Section 9 text")

        # Same page with Begin Date / End Date labels but dates not necessarily on the same parsed line.
        begin_match = re.search(r"Begin\s+Date\s*[:\-]?\s*(?:AD\s*)?(\d{3,4})", context_text, flags=re.IGNORECASE)
        end_match = re.search(r"End\s+Date\s*[:\-]?\s*(?:AD\s*)?(\d{3,4})", context_text, flags=re.IGNORECASE)
        if begin_match and end_match:
            add_date_range(ranges, int(begin_match.group(1)), int(end_match.group(1)), "Begin/End Date labels in Section 9 text")

    ranges.sort(key=lambda item: (item["start"], item["end"], item["estimated"]))
    return ranges

def get_component_date_ranges_for_extraction(text, widgets):
    return collect_component_date_ranges(text, widgets)


def extract_begin_date(text, widgets, row):
    ranges = get_component_date_ranges_for_extraction(text, widgets)
    if not ranges:
        return "", ""
    begin = min(item["start"] for item in ranges)
    evidence = "; ".join(unique_preserve_order([item["evidence"] for item in ranges if item.get("evidence")]))
    return str(begin), evidence


def extract_end_date(text, widgets, row):
    ranges = get_component_date_ranges_for_extraction(text, widgets)
    if not ranges:
        return "", ""
    end = max(item["end"] for item in ranges)
    evidence = "; ".join(unique_preserve_order([item["evidence"] for item in ranges if item.get("evidence")]))
    return str(end), evidence


def extract_estimated_dates(text, widgets, row):
    ranges = get_component_date_ranges_for_extraction(text, widgets)
    if ranges:
        estimated_values = unique_preserve_order([item["estimated"] for item in ranges])
        evidence = "; ".join(unique_preserve_order([item["evidence"] for item in ranges if item.get("evidence")]))
        return "; ".join(estimated_values), evidence

    # Conservative non-numeric period fallback.
    # Earliest Period: Late Archaic / Latest Period: Basketmaker.
    contexts = []
    for page_no in range(1, MAX_PAGES_PER_PDF + 1):
        page_text = get_page_text(text, page_no)
        if not page_text:
            continue
        lower = page_text.lower()
        if "period of occupation" in lower or "earliest period" in lower or "latest period" in lower:
            contexts.append(page_text)
    context_text = "\n".join(contexts) or text

    earliest = ""
    latest = ""
    m = re.search(r"Earliest\s+Period\s*[:\-]?\s*([^\n\r]+)", context_text, flags=re.IGNORECASE)
    if m:
        earliest = normalize_simple_value(re.split(r"\b(?:Begin\s+Date|Latest\s+Period|End\s+Date|Dating\s+Status)\b", m.group(1), maxsplit=1, flags=re.IGNORECASE)[0])
    m = re.search(r"Latest\s+Period\s*[:\-]?\s*([^\n\r]+)", context_text, flags=re.IGNORECASE)
    if m:
        latest = normalize_simple_value(re.split(r"\b(?:Begin\s+Date|End\s+Date|Dating\s+Status|Basis\s+for)\b", m.group(1), maxsplit=1, flags=re.IGNORECASE)[0])

    def good_period(v):
        if not v:
            return ""
        if re.search(r"\d", v):
            return ""
        if len(v) > 60:
            return ""
        if re.search(r"unknown|none|n/a|if\s+any|begin\s+date|end\s+date", v, flags=re.IGNORECASE):
            return ""
        return v

    earliest = good_period(earliest)
    latest = good_period(latest)
    if earliest and latest and earliest.lower() != latest.lower():
        return f"{earliest} to {latest}", "Earliest/Latest Period text fallback"
    if earliest:
        return earliest, "Earliest Period text fallback"
    if latest:
        return latest, "Latest Period text fallback"

    # Phase 2C legacy period/ceramic fallback for scanned handwritten forms.
    legacy_lower = text.lower()
    legacy_dates = []

    if re.search(r"\bpueblo\s*iii\s*[-/ ]\s*iv\b|\bp\s*iii\s*[-/ ]\s*iv\b|\bp\s*3\s*[-/ ]\s*4\b|\bpiii\s*[-/ ]\s*piv\b", legacy_lower):
        legacy_dates.append("Pueblo III-IV")

    elif re.search(r"\bpueblo\s*iii\b|\bp\s*iii\b|\bp\s*3\b|\bpiii\b", legacy_lower):
        legacy_dates.append("Pueblo III")

    elif re.search(r"\bpueblo\s*iv\b|\bp\s*iv\b|\bp\s*4\b|\bpiv\b", legacy_lower):
        legacy_dates.append("Pueblo IV")

    ceramic_terms = []
    if "biscuit a" in legacy_lower:
        ceramic_terms.append("Biscuit A")
    if "biscuit b" in legacy_lower:
        ceramic_terms.append("Biscuit B")
    if "wiyo" in legacy_lower:
        ceramic_terms.append("Wiyo")

    if ceramic_terms:
        legacy_dates.extend(ceramic_terms)

    legacy_dates = unique_preserve_order(legacy_dates)

    if legacy_dates:
        return "; ".join(legacy_dates), "Phase 2C legacy period/ceramic terms"
    return "", ""

def extract_multi_component(text, widgets, row):
    # Modern form total component count.
    for raw_value, evidence in get_all_widget_values(widgets, MODERN_LA_WIDGETS["Component Count"]):
        count_text = digits_only(raw_value)
        if count_text:
            count = int(count_text)
            if count > 1:
                return "Y", evidence
            if count == 1:
                return "N", evidence

    patterns = [
        r"(?:No\.?|Mo\.?)\s+of\s+Temporal\s+Components\s*[:#]?\s*(\d+)",
        r"Total\s+Number\s+of\s+Defined\s+Components\s*[:#]?\s*(\d+)",
        r"Number\s+of\s+Defined\s+Components\s*[:#\-]?\s*(\d+)",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            count = int(match.group(1))
            return ("Y" if count > 1 else "N"), f"regex component count: {pattern}"

    ranges = collect_component_date_ranges(text, widgets)
    if len(ranges) > 1:
        return "Y", "multiple explicit component/date ranges found"
    if len(ranges) == 1:
        return "N", "one explicit component/date range found"

    # If a form has one Site/Component Type and no Component #2 content, treat as single component.
    if re.search(r"\bComponent\s+#\s*1\b|\bComponent\s*#1\b|\bNumber\s+of\s+Defined\s+Components\s*[:#\-]?\s*1\b", text, flags=re.IGNORECASE):
        return "N", "one component indicated in Section 9 text"

    legacy_lower = text.lower()

    if re.search(r"\bsingle\s+component\b", legacy_lower):
        return "N", "Phase 2C legacy text states single component"

    if re.search(r"\bmulti[- ]component\b|\bmultiple\s+components\b", legacy_lower):
        return "Y", "Phase 2C legacy text states multiple components"

    return "", ""

EXTRACTORS = {
    "LA No.": extract_la_no,
    "Site Name(s)": extract_site_name,
    "Alternate Site Number(s) / Field Number(s)": extract_other_site_number,
    "Last Recording Year": extract_recording_year,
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


def apply_verified_source_transcriptions(pdf_path, values, evidence, notes):
    """Project-specific visual transcriptions are unavailable in this copy."""
    return


def apply_nrhp_recommendation_policy(
    pdf_results,
    final_values,
    final_sources,
    final_ranks,
    final_evidence,
):
    """Re-select only NRHP recommendation fields from chronologically ordered sources.

    Source results are already ordered by the shared activity hierarchy.  The
    first explicit Section 4 National Register recommendation controls.  A
    later omission does not erase an older recommendation, and the separate
    SHPO consultation is never substituted for the recorder's recommendation.
    """
    eligibility_candidate = None
    for result in pdf_results:
        value = clean_text(result.get("values", {}).get("NRHP Eligibility"))
        evidence_text = clean_text(result.get("evidence", {}).get("NRHP Eligibility"))
        if not value or "shpo determination" in evidence_text.casefold():
            continue
        eligibility_candidate = (result, value, evidence_text)
        break

    if eligibility_candidate is None:
        return

    result, eligibility, eligibility_evidence = eligibility_candidate
    final_values["NRHP Eligibility"] = eligibility
    final_sources["NRHP Eligibility"] = result.get("filename", "")
    final_ranks["NRHP Eligibility"] = result.get("priority_rank", "")
    final_evidence["NRHP Eligibility"] = eligibility_evidence

    if eligibility != "Eligible":
        final_values["Eligibility Criteria"] = "N/A"
        final_sources["Eligibility Criteria"] = result.get("filename", "")
        final_ranks["Eligibility Criteria"] = result.get("priority_rank", "")
        final_evidence["Eligibility Criteria"] = (
            "N/A because the controlling National Register recommendation is not Eligible"
        )
        return

    criteria_candidate = None
    for candidate_result in pdf_results:
        value = clean_text(candidate_result.get("values", {}).get("Eligibility Criteria"))
        evidence_text = clean_text(candidate_result.get("evidence", {}).get("Eligibility Criteria"))
        # References that distinguish the National Register recommendation from a
        # separate SHPO section are valid evidence.  Reject only values actually
        # sourced from the SHPO determination itself.
        if not value or value == "N/A" or "shpo determination" in evidence_text.casefold():
            continue
        criteria_candidate = (candidate_result, value, evidence_text)
        break

    if criteria_candidate is None:
        final_values["Eligibility Criteria"] = "N/A"
        final_sources["Eligibility Criteria"] = result.get("filename", "")
        final_ranks["Eligibility Criteria"] = result.get("priority_rank", "")
        final_evidence["Eligibility Criteria"] = (
            "No Applicable Criteria were recorded with an Eligible National Register recommendation"
        )
        return

    criteria_result, criteria, criteria_evidence = criteria_candidate
    final_values["Eligibility Criteria"] = criteria
    final_sources["Eligibility Criteria"] = criteria_result.get("filename", "")
    final_ranks["Eligibility Criteria"] = criteria_result.get("priority_rank", "")
    final_evidence["Eligibility Criteria"] = criteria_evidence

# Project-specific coordinate corrections and manual record overrides were removed.
HANDWRITTEN_UTM_CORRECTIONS = {}


def apply_phase2a_la_overrides(site_id, final_values, final_sources, final_ranks, final_evidence):
    """Project-specific overrides are intentionally unavailable in this copy."""
    return


def apply_legacy_coordinate_concordance_fallback(*args, **kwargs):
    """Project-specific coordinate concordance data are unavailable in this copy."""
    return False

# -----------------------------
# EXTRACTION LOGIC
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
        "values": {},
        "evidence": {},
        "notes": [],
    }

    if pdf_path is None or not pdf_path.exists():
        result["notes"].append("PDF path not found")
        return result

    try:
        print(f"  PDF: {filename}", flush=True)
        text, widgets = read_pdf_text_and_widgets(pdf_path, site_id=site_id)
    except Exception as error:
        result["notes"].append(f"PDF read error: {error}")
        return result

    if len(text.strip()) < 50:
        result["notes"].append("Very little embedded text found; OCR may be needed later")

    for field in FIELDS:
        value, evidence = EXTRACTORS[field](text, widgets, row)
        result["values"][field] = clean_text(value)
        result["evidence"][field] = clean_text(evidence)

    apply_verified_source_transcriptions(
        pdf_path,
        result["values"],
        result["evidence"],
        result["notes"],
    )

    return result


def choose_final_values(site_id, pdf_results):
    final_values = {field: "" for field in FIELDS}
    final_sources = {field: "" for field in FIELDS}
    final_ranks = {field: "" for field in FIELDS}
    final_evidence = {field: "" for field in FIELDS}
    final_activity_dates = {field: "" for field in FIELDS}
    final_chronology_status = {field: "" for field in FIELDS}
    final_chronology_basis = {field: "" for field in FIELDS}

    notes = []
    needs_review = False
    all_found_values = defaultdict(list)

    for result in pdf_results:
        if result["notes"]:
            notes.extend([f"{result['filename']}: {note}" for note in result["notes"]])

        for field in FIELDS:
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

            # First found value wins because PDFs are priority sorted.
            if not final_values[field]:
                final_values[field] = value
                final_sources[field] = result["filename"]
                final_ranks[field] = result["priority_rank"]
                final_evidence[field] = result["evidence"].get(field, "")
                final_activity_dates[field] = result.get("activity_date", "")
                final_chronology_status[field] = result.get("chronology_status", "")
                final_chronology_basis[field] = result.get("chronology_basis", "")

    # Missing/data convention rules.
    if not final_values["Site Name(s)"]:
        final_values["Site Name(s)"] = "N/A"
        notes.append("Site Name(s) not found; entered N/A")

    if not final_values["Alternate Site Number(s) / Field Number(s)"]:
        final_values["Alternate Site Number(s) / Field Number(s)"] = "N/A"
        notes.append("Alternate Site Number(s) / Field Number(s) not found; entered N/A")

    if not final_values["LA No."]:
        needs_review = True
        notes.append("LA No. not found")

    if not final_values["NRHP Eligibility"]:
        notes.append("NRHP Eligibility not found; left blank")

    # Eligibility Criteria rule.
    eligibility_value = final_values["NRHP Eligibility"]
    criteria_value = final_values["Eligibility Criteria"]

    if eligibility_value in {"Not Eligible", "Undetermined"}:
        if criteria_value and criteria_value != "N/A":
            notes.append(
                f"Eligibility Criteria value '{criteria_value}' was found, but final NRHP Eligibility is "
                f"{eligibility_value}; entered N/A for Eligibility Criteria."
            )
        final_values["Eligibility Criteria"] = "N/A"
        final_sources["Eligibility Criteria"] = final_sources["NRHP Eligibility"]
        final_ranks["Eligibility Criteria"] = final_ranks["NRHP Eligibility"]
        final_evidence["Eligibility Criteria"] = "N/A because NRHP Eligibility is not Eligible"
        final_activity_dates["Eligibility Criteria"] = final_activity_dates["NRHP Eligibility"]
        final_chronology_status["Eligibility Criteria"] = final_chronology_status["NRHP Eligibility"]
        final_chronology_basis["Eligibility Criteria"] = final_chronology_basis["NRHP Eligibility"]

    elif eligibility_value == "Eligible":
        if not criteria_value:
            final_values["Eligibility Criteria"] = "N/A"
            needs_review = True
            notes.append("NRHP Eligibility is Eligible but no Eligibility Criteria was found; entered N/A")

    else:
        if not criteria_value:
            final_values["Eligibility Criteria"] = "N/A"
            notes.append("Eligibility Criteria not found; entered N/A")
        else:
            needs_review = True
            notes.append("Eligibility Criteria found but NRHP Eligibility is missing; review needed")

    for field in ["Last Recording Year", "UTM_Zone", "UTM_Easting", "UTM_Northing"]:
        if not final_values[field]:
            notes.append(f"{field} not found; left blank")

    for field in [
    "Cultural Affiliation",
    "Begin_Date",
    "End_Date",
    "Estimated Dates",
    "Multi-component",
    "Number of Features",
    "Site Components",
    ]:
        if not final_values[field]:
            notes.append(f"{field} not found; left blank")

    # LA No. should match Site ID.
    match = re.fullmatch(r"LA(\d+)", site_id)
    if match and final_values["LA No."] and final_values["LA No."] != match.group(1):
        needs_review = True
        notes.append(f"LA No. conflicts with Site ID: Site ID {site_id}, extracted {final_values['LA No.']}")

    # Validation rules.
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

    if final_values["NRHP Eligibility"] and final_values["NRHP Eligibility"] not in ALLOWED_NRHP_VALUES:
        needs_review = True
        notes.append("NRHP Eligibility is not an allowed value")

    criteria = final_values["Eligibility Criteria"]
    if criteria and criteria != "N/A":
        criteria_letters = [part.strip() for part in criteria.split(",")]
        invalid_letters = [letter for letter in criteria_letters if letter not in ALLOWED_CRITERIA_VALUES]
        if invalid_letters:
            needs_review = True
            notes.append(f"Eligibility Criteria contains invalid values: {', '.join(invalid_letters)}")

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

        elif final_values["Number of Features"] == "0" and final_values["Site Components"]:
            feature_like_components = {
                "Midden",
                "Roomblock",
                "Kiva",
                "Structure",
                "Hearth",
                "Pit",
                "Thermal Feature",
                "Rock Art",
                "Wall",
                "Foundation",
                "Terrace",
                "Field House",
            }

            site_component_values = {
                part.strip()
                for part in final_values["Site Components"].split(";")
                if part.strip()
            }

            if site_component_values & feature_like_components:
                final_values["Number of Features"] = ""
                final_sources["Number of Features"] = ""
                final_ranks["Number of Features"] = ""
                final_evidence["Number of Features"] = ""
                final_activity_dates["Number of Features"] = ""
                final_chronology_status["Number of Features"] = ""
                final_chronology_basis["Number of Features"] = ""
                needs_review = True
                notes.append("Number of Features was 0 but feature-like Site Components were populated; blanked feature count for review")

    # Conflict detection.
    for field, items in all_found_values.items():
        if not final_values[field]:
            continue

        winning_rank = final_ranks[field]
        same_rank_items = [item for item in items if item["rank"] == winning_rank]
        same_rank_unique = unique_preserve_order([item["value"] for item in same_rank_items])

        if len(same_rank_unique) > 1:
            needs_review = True
            examples = "; ".join(
                f"{item['value']} ({item['filename']}, activity date {item['activity_date'] or 'unresolved'}, rank {item['rank']})"
                for item in same_rank_items[:8]
            )
            notes.append(f"Same-priority conflicting values for {field}: {examples}")
            continue

        all_unique = unique_preserve_order([item["value"] for item in items])
        if len(all_unique) > 1:
            examples = "; ".join(
                f"{item['value']} ({item['filename']}, activity date {item['activity_date'] or 'unresolved'}, rank {item['rank']})"
                for item in items[:8]
            )
            notes.append(
                f"Lower-priority alternate values found for {field}; retained highest-priority value. {examples}"
            )
            if FLAG_LOWER_PRIORITY_CONFLICTS:
                needs_review = True

    optional_na_ok = {
        "Site Name(s)",
        "Alternate Site Number(s) / Field Number(s)",
        "Eligibility Criteria",
        "Data Entry Comments",
    } 

    missing_fields = []
    for field in FIELDS:
        value = final_values[field]
        if not value:
            missing_fields.append(field)
        elif value == "N/A" and field not in optional_na_ok:
            missing_fields.append(field)

    apply_phase2a_la_overrides(site_id, final_values, final_sources, final_ranks, final_evidence)
    apply_la_alt_id_override(site_id, final_values, final_sources, final_ranks, final_evidence)
    apply_expert_rules(site_id, final_values, final_sources, final_ranks, final_evidence)
    apply_nrhp_recommendation_policy(
        pdf_results,
        final_values,
        final_sources,
        final_ranks,
        final_evidence,
    )
    apply_legacy_coordinate_concordance_fallback(
        site_id,
        final_values,
        final_sources,
        final_ranks,
        final_evidence,
        final_activity_dates,
        final_chronology_status,
        final_chronology_basis,
    )

    # Reconcile provenance after source-supported overrides.  This avoids a
    # manual cell override carrying the date metadata of the previously chosen PDF.
    for field in FIELDS:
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
            final_chronology_basis[field] = (
                clean_text(final_evidence.get(field))
                or "No controlling document date applies to this derived/default value"
            )

    # A feature-bearing artifact scatter is the more specific component. Keep
    # the final list ordered and deduplicated without repeating its generic
    # Artifact Scatter label.
    components = unique_preserve_order([
        part.strip()
        for part in final_values.get("Site Components", "").split(";")
        if part.strip()
    ])
    if "Artifact Scatter with Features" in components:
        components = [part for part in components if part != "Artifact Scatter"]
    if "Pithouse" in components and "Kiva" in components:
        # Legacy forms often label the same uncertain depression as
        # "pithouse/Kiva" in narrative and "Pit depression (Kiva)" in the
        # table.  Keep one component label rather than double-counting it.
        components = [part for part in components if part != "Kiva"]
    final_values["Site Components"] = "; ".join(components)

    # Run the shared presentation normalizer after every source-backed override
    # and reconciliation step.  This guarantees a newly supported Begin/End
    # pair also supplies a canonical raw-range Estimated Dates value.
    apply_expert_rules(site_id, final_values, final_sources, final_ranks, final_evidence)

    # Project-specific review clearances and intentional-blank policies are
    # omitted from this distributable copy.
    phase2a_review_cleared_sites = set()
    phase2a_allow_unknown_dates_sites = set()
    phase2a_intentional_blank_fields = {}

    # Recompute missing fields after generic extraction.
    missing_fields = []
    for field in FIELDS:
        value = final_values[field]

        if field == "Data Entry Comments":
            continue

        if field in phase2a_intentional_blank_fields.get(site_id, set()):
            continue

        if not value:
            missing_fields.append(field)
        elif value == "N/A" and field not in optional_na_ok:
            missing_fields.append(field)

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
    pdf_results = []
    for row in site_rows:
        pdf_results.append(extract_from_pdf(site_id, row))
    summary = choose_final_values(site_id, pdf_results)
    return summary, pdf_results


# -----------------------------
# OUTPUT
# -----------------------------

def style_workbook(wb):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for sheet in wb.worksheets:
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(wrap_text=True, vertical="top")

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for col_idx, col_cells in enumerate(sheet.columns, start=1):
            max_len = 0
            for cell in col_cells:
                value = clean_text(cell.value)
                max_len = max(max_len, min(len(value), 80))
            width = max(10, min(max_len + 2, 48))
            sheet.column_dimensions[get_column_letter(col_idx)].width = width

        for row_cells in sheet.iter_rows():
            for cell in row_cells:
                cell.alignment = Alignment(wrap_text=True, vertical="top")


def write_output(site_summaries, all_pdf_results, all_site_rows, skipped_rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "LA Batch 3 Extraction"

    headers = [
        "Site ID",
        *FIELDS,
        *[f"Source PDF - {field}" for field in FIELDS],
        *[f"Activity Date - {field}" for field in FIELDS],
        *[f"Chronology Status - {field}" for field in FIELDS],
        *[f"Chronology Basis - {field}" for field in FIELDS],
        *[f"Priority Rank - {field}" for field in FIELDS],
        *[f"Evidence - {field}" for field in FIELDS],
        "Needs Review",
        "Missing Fields",
        "Notes",
    ]
    ws.append(headers)

    for summary in site_summaries:
        row = [
            summary["site_id"],
            *[summary["final_values"][field] for field in FIELDS],
            *[summary["final_sources"][field] for field in FIELDS],
            *[summary["final_activity_dates"][field] for field in FIELDS],
            *[summary["final_chronology_status"][field] for field in FIELDS],
            *[summary["final_chronology_basis"][field] for field in FIELDS],
            *[summary["final_ranks"][field] for field in FIELDS],
            *[summary["final_evidence"][field] for field in FIELDS],
            "Yes" if summary["needs_review"] else "No",
            "; ".join(summary["missing_fields"]),
            excel_safe(" | ".join(summary["notes"])),
        ]
        ws.append(row)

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
        for field in FIELDS:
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

    files_ws = wb.create_sheet("PDFs Checked")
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

    for row_data in all_site_rows:
        files_ws.append([
            normalize_site_id(row_data.get("Site ID")),
            row_data.get("Priority Rank", ""),
            row_data.get("Original Filename", ""),
            "[REDACTED SOURCE PATH]",
            row_data.get("Final Activity Number", ""),
            row_data.get("Activity Number Source", ""),
            row_data.get("Activity Group", ""),
            row_data.get("Activity Date", ""),
            row_data.get("Activity Year", ""),
            row_data.get("Chronology Status", ""),
            row_data.get("Chronology Basis", ""),
            row_data.get("Priority Basis", ""),
            row_data.get("Needs Review", ""),
            excel_safe(row_data.get("Notes", "")),
        ])

    review_ws = wb.create_sheet("Review Summary")
    review_headers = ["Site ID", "Needs Review", "Missing Fields", "Notes"]
    review_ws.append(review_headers)

    for summary in site_summaries:
        if summary["needs_review"] or summary["missing_fields"]:
            review_ws.append([
                summary["site_id"],
                "Yes" if summary["needs_review"] else "No",
                "; ".join(summary["missing_fields"]),
                excel_safe(" | ".join(summary["notes"])),
            ])

    skipped_ws = wb.create_sheet("Skipped Rows")
    skipped_headers = ["Folder Type", "Site ID", "Original Filename", "Source Path (redacted)", "Skip Reason", "Notes"]
    skipped_ws.append(skipped_headers)

    for row_data in skipped_rows:
        skipped_ws.append([
            row_data.get("Folder Type", ""),
            row_data.get("Site ID", ""),
            row_data.get("Original Filename", ""),
            "[REDACTED SOURCE PATH]",
            row_data.get("Skip Reason", ""),
            excel_safe(row_data.get("Notes", "")),
        ])

    run_ws = wb.create_sheet("Run Summary")
    total_sites = len(site_summaries)
    review_sites = sum(1 for summary in site_summaries if summary["needs_review"])
    sites_with_missing = sum(1 for summary in site_summaries if summary["missing_fields"])
    total_pdfs = len(all_pdf_results)

    run_ws.append(["Metric", "Value"])
    run_ws.append(["Output file", str(OUTPUT_XLSX)])
    run_ws.append(["Activity index", str(ACTIVITY_INDEX)])
    run_ws.append(["Folder type processed", FOLDER_TYPE])
    run_ws.append(["Fields extracted", ", ".join(FIELDS)])
    run_ws.append(["Sites processed", total_sites])
    run_ws.append(["PDF rows processed", total_pdfs])
    run_ws.append(["Sites needing review", review_sites])
    run_ws.append(["Sites with missing fields", sites_with_missing])
    run_ws.append(["Skipped rows", len(skipped_rows)])
    run_ws.append(["Max pages per PDF", "All pages" if MAX_PAGES_PER_PDF is None else MAX_PAGES_PER_PDF])
    run_ws.append(["Expected UTM Zone", EXPECTED_UTM_ZONE])
    run_ws.append(["Require expected UTM Zone", REQUIRE_EXPECTED_UTM_ZONE])
    run_ws.append(["Present/current date normalized to", PRESENT_END_YEAR])
    run_ws.append(["Lower-priority conflicts force review", FLAG_LOWER_PRIORITY_CONFLICTS])
    run_ws.append(["OCR cache directory", str(OCR_CACHE_DIR)])
    run_ws.append(["OCR cache force rebuild", OCR_FORCE_REBUILD])
    run_ws.append(["OCR cache hits", OCR_STATS["cache_hits"]])
    run_ws.append(["OCR cache misses", OCR_STATS["cache_misses"]])
    run_ws.append(["OCR pages executed", OCR_STATS["pages_ocrd"]])
    run_ws.append(["OCR failures", OCR_STATS["failures"]])
    run_ws.append(["OCR elapsed seconds", round(OCR_STATS["seconds"], 2)])

    style_workbook(wb)
    wb.save(OUTPUT_XLSX)

def write_clean_submission_output(site_summaries):
    """
    Creates a clean workbook that matches the final LA submission format.
    This workbook intentionally excludes helper/source/evidence columns.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "LA"

    ws.append(FINAL_LA_COLUMNS)

    for summary in site_summaries:
        row = []

        for column in FINAL_LA_COLUMNS:
            value = summary["final_values"].get(column, "")
            
            if column == "Alternate Site Number(s) / Field Number(s)":
                # Final safety cleanup for obvious OCR junk.
                source = summary["final_sources"].get(column, "")
                manually_verified = source.startswith("Manual source-verified LA alternate-ID audit:")
                if value and value != "N/A" and not manually_verified:
                    cleaned_value = clean_other_site_candidate(value, {"Site ID": summary["site_id"]})
                    value = cleaned_value if cleaned_value else "N/A"

            if column == "Number of Features":
                site_components = summary["final_values"].get("Site Components", "")

                feature_like_components = {
                    "Midden",
                    "Roomblock",
                    "Kiva",
                    "Structure",
                    "Hearth",
                    "Pit",
                    "Thermal Feature",
                    "Rock Art",
                    "Wall",
                    "Foundation",
                    "Terrace",
                    "Field House",
                }

                site_component_values = {
                    part.strip()
                    for part in site_components.split(";")
                    if part.strip()
                }

                if value == "0" and site_component_values & feature_like_components:
                    value = ""
            if column == "Estimated Dates":
                # Very long estimated-date strings are often broad multi-source aggregations.
                # Preserve compact values accepted through direct visual review.
                evidence = summary["final_evidence"].get("Estimated Dates", "")
                if value and value.count(";") >= 3 and "visual review" not in evidence.casefold():
                    value = normalize_estimated_dates(
                        "",
                        summary["final_values"].get("Begin_Date", ""),
                        summary["final_values"].get("End_Date", ""),
                    )

            row.append(value)

        ws.append(row)

    # Basic formatting.
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for col_idx, col_cells in enumerate(ws.columns, start=1):
        max_len = 0

        for cell in col_cells:
            value = clean_text(cell.value)
            max_len = max(max_len, min(len(value), 80))

        width = max(12, min(max_len + 2, 45))
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for row_cells in ws.iter_rows():
        for cell in row_cells:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(CLEAN_OUTPUT_XLSX)

# -----------------------------
# MAIN
# -----------------------------

def main():
    all_rows = read_activity_index(ACTIVITY_INDEX)
    la_rows, skipped_rows = get_la_rows(all_rows)
    site_groups = group_rows_by_site(la_rows)

    if not site_groups:
        raise RuntimeError("No LA site groups found in activity_index.xlsx")

    print(f"Found {len(site_groups)} LA sites.")
    print(f"Found {len(la_rows)} LA PDF rows to process.")
    if skipped_rows:
        print(f"Skipped {len(skipped_rows)} LA rows with non-standard site IDs.")
    print("Processing...")

    site_summaries = []
    all_pdf_results = []
    all_site_rows = []
    total_sites = len(site_groups)

    for index, (site_id, site_rows) in enumerate(site_groups.items(), start=1):
        print(f"[{index}/{total_sites}] {site_id}: {len(site_rows)} PDF rows")
        summary, pdf_results = process_site(site_id, site_rows)
        site_summaries.append(summary)
        all_pdf_results.extend(pdf_results)
        all_site_rows.extend(site_rows)

    write_output(site_summaries, all_pdf_results, all_site_rows, skipped_rows)
    write_clean_submission_output(site_summaries)

    review_count = sum(1 for summary in site_summaries if summary["needs_review"])
    missing_count = sum(1 for summary in site_summaries if summary["missing_fields"])

    print("\nDone.")
    print(f"Created audit workbook: {OUTPUT_XLSX}")
    print(f"Created clean submission workbook: {CLEAN_OUTPUT_XLSX}")
    print(f"Sites processed: {len(site_summaries)}")
    print(f"Sites needing review: {review_count}")
    print(f"Sites with missing fields: {missing_count}")
    print(
        "OCR summary: "
        f"cache hits={OCR_STATS['cache_hits']}, cache misses={OCR_STATS['cache_misses']}, "
        f"pages executed={OCR_STATS['pages_ocrd']}, failures={OCR_STATS['failures']}, "
        f"elapsed={OCR_STATS['seconds']:.2f}s",
        flush=True,
    )


if __name__ == "__main__":
    main()
