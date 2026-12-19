"""
excel_sync.py
-------------
Handles SQLite database setup and flexible parsing of all school Excel (.xlsx) files.

Designed specifically to tolerate real-world spreadsheet quirks such as:
- Extra spaces, inconsistent casing, and punctuation in column headers
- Known header typos ("Ganga" for "Name" in Jr Inter CEC, "Mather Name" in 6th A)
- Missing or blank Class / Roll No columns (inferred from filename / sequential numbers)
- Empty trailing rows with only a class or roll number filled in
- Mixed date formats (Excel datetimes, DD/MM/YYYY, YYYY-MM-DD, DD/M/YY,
  double slashes like "9/11//2015", missing slashes like "19/52013", extra spaces)
- Aadhaar spacing/backtick typos (normalized cleanly to 4-4-4 digits when 12 digits)
- Multi-row headers in the 10th Class Master Sheet ("10TH NR 2026-27")
- Optional future columns in the Teachers file (Aadhaar Number, Experience)
"""

from __future__ import annotations

import os
import re
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd


# ---------------------------------------------------------------------------
# Database Schema & Connection Helpers
# ---------------------------------------------------------------------------

def get_db_connection(db_path: str) -> sqlite3.Connection:
    """Open a SQLite connection configured to return dict-like rows."""
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    return conn


def init_db(db_path: str) -> None:
    """Create the 3 core tables (plus a tiny settings table) if they do not exist."""
    conn = get_db_connection(db_path)
    try:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS school_info (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                school_name TEXT NOT NULL,
                district TEXT NOT NULL,
                udise_code TEXT,
                principal_name TEXT,
                principal_phone TEXT,
                email TEXT,
                principal_qualification TEXT,
                aadhaar_display_mode TEXT DEFAULT 'masked',
                updated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS students (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                class_name TEXT NOT NULL,
                roll_no INTEGER NOT NULL,
                student_name TEXT NOT NULL,
                dob TEXT,
                aadhaar_no TEXT,
                father_name TEXT,
                mother_name TEXT,
                source_file TEXT
            );

            CREATE TABLE IF NOT EXISTS teachers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                teacher_name TEXT NOT NULL,
                classes_teaching TEXT,
                subject_position TEXT,
                aadhaar_no TEXT,
                experience TEXT,
                source_file TEXT
            );

            CREATE INDEX IF NOT EXISTS idx_students_class_roll
                ON students (class_name, roll_no);

            CREATE INDEX IF NOT EXISTS idx_teachers_aadhaar
                ON teachers (aadhaar_no);
            """
        )

        # Ensure there is always a single metadata row (id = 1)
        existing = conn.execute("SELECT id FROM school_info WHERE id = 1").fetchone()
        if not existing:
            conn.execute(
                """
                INSERT INTO school_info (
                    id, school_name, district, udise_code,
                    principal_name, principal_phone, email,
                    principal_qualification, aadhaar_display_mode, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    1,
                    "APSWREIS JR. College Jangareddygudem",
                    "Eluru District, Jangareddygudem",
                    "",
                    "G.V. Lalitha Kumari",
                    "",
                    "",
                    "",
                    "masked",
                    datetime.now().strftime("%d/%m/%Y %I:%M %p"),
                ),
            )
        conn.commit()
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Normalization & Cleanup Utilities
# ---------------------------------------------------------------------------

def normalize_header(value: Any) -> str:
    """
    Normalize an Excel column header for flexible matching:
    - Convert to string
    - Replace newlines with spaces
    - Lowercase
    - Remove punctuation
    - Collapse multiple spaces into one
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).replace("\n", " ").replace("\r", " ").lower()
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def clean_text(value: Any) -> str:
    """Convert cell value to a clean single-spaced string, or empty string if null."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).replace("\u00a0", " ").replace("\n", " ").replace("\r", " ")
    text = re.sub(r"\s+", " ", text).strip()
    if text.lower() in {"nan", "none", "null", "n/a", "-"}:
        return ""
    # Strip trailing ".0" from numeric values read as floats (e.g., phone numbers, roll numbers)
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return text


def clean_aadhaar(value: Any) -> str:
    """
    Clean an Aadhaar number:
    - Remove extra spaces, backticks, hyphens, and stray punctuation.
    - Format 12-digit numbers nicely as 'XXXX XXXX XXXX'.
    - Preserve other digit strings cleanly without crashing if incomplete.
    """
    raw = clean_text(value)
    if not raw:
        return ""
    digits = re.sub(r"\D", "", raw)
    if not digits:
        return ""
    if len(digits) == 12:
        return f"{digits[0:4]} {digits[4:8]} {digits[8:12]}"
    return digits


def mask_aadhaar(aadhaar: str) -> str:
    """Return a privacy-friendly masked Aadhaar string like 'XXXX XXXX 9447'."""
    digits = re.sub(r"\D", "", aadhaar or "")
    if not digits:
        return "Not provided"
    if len(digits) >= 4:
        return f"XXXX XXXX {digits[-4:]}"
    return "XXXX"


def format_date_dmy(year: int, month: int, day: int) -> str:
    """Format validated date components as DD/MM/YYYY."""
    try:
        dt = datetime(year, month, day)
        return dt.strftime("%d/%m/%Y")
    except ValueError:
        return f"{day:02d}/{month:02d}/{year:04d}"


def normalize_dob(value: Any) -> str:
    """
    Normalize mixed DOB formats into DD/MM/YYYY:
    - Excel datetime / Timestamp / pandas Timestamp objects
    - ISO strings like '2015-01-05' or '2015-01-05 00:00:00'
    - Slash strings like '14/3/2015', '23/10/16', '25/ 4/2011', '9/11//2015'
    - Missing-slash typo like '19/52013'
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""

    # Already a Python/pandas datetime object
    if isinstance(value, (datetime, pd.Timestamp)):
        return value.strftime("%d/%m/%Y")

    text = clean_text(value)
    if not text:
        return ""

    # Strip time portion if present (e.g., '2015-01-05 00:00:00')
    text = re.sub(r"\s+\d{1,2}:\d{2}(:\d{2})?$", "", text)

    # ISO format: YYYY-MM-DD (or YYYY/MM/DD)
    iso_match = re.fullmatch(r"(\d{4})[-/\.](\d{1,2})[-/\.](\d{1,2})", text)
    if iso_match:
        y, m, d = int(iso_match.group(1)), int(iso_match.group(2)), int(iso_match.group(3))
        if 1 <= m <= 12 and 1 <= d <= 31:
            return format_date_dmy(y, m, d)
        # If Excel flipped day/month in YYYY-DD-MM
        if 1 <= d <= 12 and 1 <= m <= 31:
            return format_date_dmy(y, d, m)

    # Fix missing slash typo like "19/52013" -> "19/5/2013"
    missing_slash = re.fullmatch(r"(\d{1,2})\s*/\s*(\d{1,2})(\d{4})", text)
    if missing_slash:
        d = int(missing_slash.group(1))
        m = int(missing_slash.group(2))
        y = int(missing_slash.group(3))
        if 1 <= m <= 12 and 1 <= d <= 31:
            return format_date_dmy(y, m, d)

    # Collapse spaces around slashes/dashes and repeated slashes ("9/11//2015", "25/ 4/2011")
    cleaned = re.sub(r"[/\-]+", "/", text)
    cleaned = re.sub(r"\s*/\s*", "/", cleaned)

    # DD/MM/YYYY or DD/MM/YY
    dmy_match = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", cleaned)
    if dmy_match:
        d, m, y = int(dmy_match.group(1)), int(dmy_match.group(2)), int(dmy_match.group(3))
        if y < 100:
            y += 2000 if y <= 30 else 1900
        if 1 <= m <= 12 and 1 <= d <= 31:
            return format_date_dmy(y, m, d)

    # Last-resort pandas parse
    parsed = pd.to_datetime(cleaned, dayfirst=True, errors="coerce")
    if pd.notna(parsed):
        return parsed.strftime("%d/%m/%Y")

    return text


def infer_class_from_filename(filename: str) -> str:
    """
    Infer a clean, standardized class name from an uploaded Excel filename.
    Examples:
        '6  Th Class  A  details.xlsx' -> '6th A'
        '6 th  B Class details.xlsx'   -> '6th B'
        '7 TH Class B  details.xlsx'   -> '7th B'
        '9th_class_details.xlsx'       -> '9th'
        'Jr Inter CEC details.xlsx'    -> 'Jr Inter CEC'
        'Jr Inter MEC details.xlsx'    -> 'Jr Inter MEC'
        'Eluru Level 2 Jangareddygedem.xlsx' -> '10th'
    """
    stem = Path(filename).stem
    norm = re.sub(r"[_\-\.]+", " ", stem).lower()
    norm = re.sub(r"\s+", " ", norm).strip()

    # Junior / Senior Inter groups
    if "jr" in norm and "inter" in norm:
        for group in ("cec", "mec", "bipc", "mpc", "hec"):
            if re.search(rf"\b{group}\b", norm):
                return f"Jr Inter {group.upper()}"
        return "Jr Inter"
    if "sr" in norm and "inter" in norm:
        for group in ("cec", "mec", "bipc", "mpc", "hec"):
            if re.search(rf"\b{group}\b", norm):
                return f"Sr Inter {group.upper()}"
        return "Sr Inter"

    # Match standalone group names if someone uploads "CEC.xlsx" or "11th CEC.xlsx"
    for group in ("cec", "mec", "bipc", "mpc", "hec"):
        if re.search(rf"\b{group}\b", norm):
            num_match = re.search(r"\b(11|12)\s*(?:th)?\b", norm)
            if num_match:
                return f"{num_match.group(1)}th {group.upper()}"
            return f"Jr Inter {group.upper()}"

    # School classes 5th - 10th with optional section A / B / C / D
    # First check explicit "class <sec>" like "6 th class a details" or "7 th class b details"
    m = re.search(r"\b(5|6|7|8|9|10|11|12|x)\s*(?:th)?\s*(?:class|std)?\s*([abcd])?\b", norm)
    if m:
        grade_raw, section = m.group(1), m.group(2)
        grade = "10" if grade_raw == "x" else grade_raw
        # Guard against picking up words like "a" inside "details" (won't match \b),
        # or "class" (already consumed).
        if section:
            return f"{grade}th {section.upper()}"
        return f"{grade}th"

    # Fallback: clean title case of filename without "details"
    cleaned = re.sub(r"\bdetails?\b", "", stem, flags=re.IGNORECASE)
    cleaned = re.sub(r"[_\s]+", " ", cleaned).strip()
    return cleaned or "General"


def class_sort_key(class_name: str) -> tuple:
    """Sort classes logically: 5th A, 6th A, 6th B, 7th B, 8th, 9th, 10th, Jr Inter CEC, ..."""
    name = (class_name or "").strip().lower()
    m = re.match(r"^(\d+)(?:st|nd|rd|th)?\s*([a-z]*)$", name)
    if m:
        return (0, int(m.group(1)), m.group(2))
    if name.startswith("jr inter"):
        return (1, 11, name)
    if name.startswith("sr inter"):
        return (1, 12, name)
    return (2, 99, name)


def normalize_school_name(name: str) -> str:
    """Clean minor typo in Excel school name ('JR.Collge' -> 'JR. College')."""
    cleaned = clean_text(name)
    if not cleaned:
        return "APSWREIS JR. College Jangareddygudem"
    cleaned = re.sub(r"jr\.?\s*collge", "JR. College", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"jr\.?\s*college", "JR. College", cleaned, flags=re.IGNORECASE)
    return cleaned


def normalize_principal_name(name: str) -> str:
    """Normalize principal name spacing and title capitalization cleanly."""
    cleaned = clean_text(name)
    if not cleaned:
        return "G.V. Lalitha Kumari"
    # Fix 'G.V.Lalitha kumari' -> 'G.V. Lalitha Kumari'
    cleaned = re.sub(r"\.([A-Za-z])", lambda m: f". {m.group(1).upper()}", cleaned)
    # Keep initials like G. V. compact -> G.V.
    cleaned = re.sub(r"\b([A-Z])\.\s+([A-Z])\.", r"\1.\2.", cleaned)
    # Title case remaining lowercase words
    parts = []
    for word in cleaned.split():
        if re.match(r"^[A-Z]\.[A-Z]\.$", word):
            parts.append(word)
        elif word.islower():
            parts.append(word.capitalize())
        else:
            parts.append(word)
    return " ".join(parts)


# ---------------------------------------------------------------------------
# File Type Detection
# ---------------------------------------------------------------------------

def detect_file_type(filepath: Path) -> str:
    """
    Classify an Excel file as one of:
    - 'tenth_master': contains sheet '10TH NR 2026-27' (or header with UDISE / Name of Candidate)
    - 'teachers': filename contains 'teacher' or headers contain 'name of the teacher' / 'position'
    - 'students': standard class-wise student sheet
    """
    wb = None
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        sheet_names = [s.strip() for s in wb.sheetnames]
        sheet_names_upper = [s.upper() for s in sheet_names]

        # Check for 10th master sheet name
        for s_upper in sheet_names_upper:
            if "10TH NR" in s_upper or "NR 2026" in s_upper:
                return "tenth_master"

        # Peek at first sheet headers
        first_sheet = wb[wb.sheetnames[0]]
        header_cells = []
        for row in first_sheet.iter_rows(min_row=1, max_row=3, values_only=True):
            for cell in row:
                norm = normalize_header(cell)
                if norm:
                    header_cells.append(norm)

        joined_headers = " | ".join(header_cells)
        if "udise" in joined_headers or "name of candidate" in joined_headers:
            return "tenth_master"
        if (
            "teacher" in filepath.name.lower()
            or "name of the teacher" in joined_headers
            or "subject position" in joined_headers
            or ("position" in joined_headers and "aadhar" not in joined_headers and "aadhaar" not in joined_headers)
        ):
            return "teachers"
    except Exception:
        if "teacher" in filepath.name.lower():
            return "teachers"
    finally:
        if wb is not None:
            wb.close()

    return "students"


# ---------------------------------------------------------------------------
# Sheet Parsers
# ---------------------------------------------------------------------------

def find_column(col_map: dict[str, str], candidates: list[str]) -> str | None:
    """
    Find the actual DataFrame column matching any normalized candidate name.
    Tries exact match first, then substring match.
    """
    # Exact match
    for cand in candidates:
        if cand in col_map:
            return col_map[cand]
    # Substring match
    for cand in candidates:
        for norm_col, orig_col in col_map.items():
            if cand in norm_col:
                return orig_col
    return None


def parse_standard_students_file(filepath: Path) -> list[dict[str, Any]]:
    """
    Parse a standard class-wise student Excel file (Sheet1).
    Handles:
    - Header typo 'ganga' -> student_name (Jr Inter CEC)
    - Header typo 'mather name' -> mother_name (6th A)
    - Missing/blank class -> inferred from filename
    - Generic numeric class like '6' when filename specifies section '6th A' / '6th B' / '7th B'
    - Missing/blank roll_no -> auto-assigned sequential row numbers per class
    - Empty trailing rows skipped automatically
    """
    with pd.ExcelFile(filepath, engine="openpyxl") as xl:
        sheet_name = "Sheet1" if "Sheet1" in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sheet_name, dtype=object)

    # Map normalized header -> original column name
    col_map = {normalize_header(c): c for c in df.columns if normalize_header(c)}

    name_col = find_column(col_map, ["name", "student name", "ganga", "name of student", "candidate"])
    class_col = find_column(col_map, ["class", "class name", "standard", "group"])
    roll_col = find_column(col_map, ["roll no", "roll number", "roll", "sl no", "s no", "sno"])
    dob_col = find_column(col_map, ["dob", "date of birth", "birth date"])
    aadhaar_col = find_column(col_map, ["aadhaar no", "aadhar no", "aadhaar number", "aadhar number", "aadhaar", "aadhar"])
    father_col = find_column(col_map, ["father name", "fathers name", "father"])
    mother_col = find_column(col_map, ["mother name", "mather name", "mothers name", "mother"])

    inferred_class = infer_class_from_filename(filepath.name)
    students: list[dict[str, Any]] = []
    used_rolls: set[int] = set()
    next_roll = 1

    # Pass 1: collect valid rows
    raw_rows: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        student_name = clean_text(row[name_col]) if name_col else ""
        if not student_name:
            # Skip empty trailing rows that only have class or roll number filled in
            continue

        raw_class = clean_text(row[class_col]) if class_col else ""
        # Prefer the more specific filename class (e.g., "6th A") if the cell is blank
        # or just a plain digit ("6", "7") without a section letter.
        if not raw_class or re.fullmatch(r"\d+", raw_class):
            class_name = inferred_class
        else:
            class_name = raw_class

        raw_roll = clean_text(row[roll_col]) if roll_col else ""
        roll_no: int | None = None
        if raw_roll:
            digits = re.sub(r"\D", "", raw_roll)
            if digits:
                roll_no = int(digits)
                used_rolls.add(roll_no)

        raw_rows.append(
            {
                "class_name": class_name,
                "roll_no": roll_no,
                "student_name": student_name,
                "dob": normalize_dob(row[dob_col]) if dob_col else "",
                "aadhaar_no": clean_aadhaar(row[aadhaar_col]) if aadhaar_col else "",
                "father_name": clean_text(row[father_col]) if father_col else "",
                "mother_name": clean_text(row[mother_col]) if mother_col else "",
                "source_file": filepath.name,
            }
        )

    # Pass 2: assign sequential roll numbers to any row where roll_no was missing
    for r in raw_rows:
        if r["roll_no"] is None:
            while next_roll in used_rolls:
                next_roll += 1
            r["roll_no"] = next_roll
            used_rolls.add(next_roll)
        next_roll = max(next_roll, r["roll_no"] + 1)
        students.append(r)

    return students


def parse_tenth_master_file(filepath: Path) -> tuple[list[dict[str, Any]], dict[str, str]]:
    """
    Parse the 10th Class Master Sheet ('10TH NR 2026-27').
    - Skips the first 2 sub-header rows so actual data starts at row index 2
    - Extracts school & principal metadata from the first valid row
    - Combines the 3 Date of Birth columns (DD, MM, YYYY) into DD/MM/YYYY
    - Normalizes Class / Standard (XTH, XTH (A), etc.) to '10th'
    - Preserves numeric Sl. No. when present; auto-assigns sequential roll numbers
      when Sl. No. is blank (e.g., the second XTH (A) block).
    """
    with pd.ExcelFile(filepath, engine="openpyxl") as xl:
        target_sheet = None
        for s in xl.sheet_names:
            if "10TH NR" in s.upper() or "NR 2026" in s.upper():
                target_sheet = s
                break
        if not target_sheet:
            target_sheet = xl.sheet_names[0]

        # Read raw grid so we can reliably inspect both header row and the 2 sub-header rows
        raw_df = xl.parse(target_sheet, header=None, dtype=object)
    if len(raw_df) < 4:
        return [], {}

    # Row 0 = primary headers; Rows 1 & 2 = sub-headers; Data starts at row index 3 (Excel row 4)
    header_row = raw_df.iloc[0].tolist()
    sub_row_2 = raw_df.iloc[2].tolist() if len(raw_df) > 2 else []

    # Locate key column indices dynamically by normalized header name
    col_indices: dict[str, int] = {}
    dob_col_idx: int | None = None

    for idx, val in enumerate(header_row):
        norm = normalize_header(val)
        if not norm:
            continue
        if norm in {"sl no", "s no", "sno"} and "sl_no" not in col_indices:
            col_indices["sl_no"] = idx
        elif "district" in norm and "district" not in col_indices:
            col_indices["district"] = idx
        elif "udise" in norm and "udise" not in col_indices:
            col_indices["udise"] = idx
        elif "name of the school" in norm and "school_name" not in col_indices:
            col_indices["school_name"] = idx
        elif "headmaster" in norm and "principal_name" not in col_indices:
            col_indices["principal_name"] = idx
        elif ("contact no" in norm or "principal" in norm and "contact" in norm) and "principal_phone" not in col_indices:
            col_indices["principal_phone"] = idx
        elif "email" in norm and "email" not in col_indices:
            col_indices["email"] = idx
        elif "name of candidate" in norm or norm == "candidate name":
            col_indices["student_name"] = idx
        elif "class" in norm or "standard" in norm:
            col_indices["class_name"] = idx
        elif "date of birth" in norm or norm == "dob":
            dob_col_idx = idx
        elif "aadhaar" in norm or "aadhar" in norm:
            col_indices["aadhaar_no"] = idx
        elif "father" in norm and "name" in norm:
            col_indices["father_name"] = idx
        elif "mother" in norm and "name" in norm:
            col_indices["mother_name"] = idx

    # Locate the 3 DOB sub-columns (DD, MM, YYYY)
    dd_idx, mm_idx, yyyy_idx = dob_col_idx, (dob_col_idx + 1 if dob_col_idx is not None else None), (dob_col_idx + 2 if dob_col_idx is not None else None)
    for idx, val in enumerate(sub_row_2):
        sub_norm = normalize_header(val)
        if sub_norm == "dd":
            dd_idx = idx
        elif sub_norm == "mm":
            mm_idx = idx
        elif sub_norm == "yyyy":
            yyyy_idx = idx

    # Data rows start right after the 2 sub-header rows (df index 2 in header=0 => raw index 3)
    data_df = raw_df.iloc[3:].reset_index(drop=True)

    metadata: dict[str, str] = {}
    students: list[dict[str, Any]] = []
    next_auto_roll = 1

    def get_cell(row: pd.Series, key: str) -> str:
        idx = col_indices.get(key)
        if idx is None or idx >= len(row):
            return ""
        return clean_text(row.iloc[idx])

    for _, row in data_df.iterrows():
        student_name = get_cell(row, "student_name")
        if not student_name:
            continue

        # Extract school & principal metadata once from the first valid row
        if not metadata:
            raw_school = get_cell(row, "school_name")
            raw_district = get_cell(row, "district")
            district_display = raw_district
            if raw_district and "jangareddygudem" not in raw_district.lower():
                if "district" not in raw_district.lower():
                    district_display = f"{raw_district} District, Jangareddygudem"
                else:
                    district_display = f"{raw_district}, Jangareddygudem"

            metadata = {
                "school_name": normalize_school_name(raw_school),
                "district": district_display or "Eluru District, Jangareddygudem",
                "udise_code": get_cell(row, "udise"),
                "principal_name": normalize_principal_name(get_cell(row, "principal_name")),
                "principal_phone": get_cell(row, "principal_phone"),
                "email": get_cell(row, "email"),
            }

        # Combine DD / MM / YYYY into DD/MM/YYYY
        dob = ""
        if dd_idx is not None and mm_idx is not None and yyyy_idx is not None:
            dd_raw = clean_text(row.iloc[dd_idx]) if dd_idx < len(row) else ""
            mm_raw = clean_text(row.iloc[mm_idx]) if mm_idx < len(row) else ""
            yy_raw = clean_text(row.iloc[yyyy_idx]) if yyyy_idx < len(row) else ""
            if dd_raw and mm_raw and yy_raw:
                try:
                    dob = format_date_dmy(int(yy_raw), int(mm_raw), int(dd_raw))
                except ValueError:
                    dob = f"{dd_raw}/{mm_raw}/{yy_raw}"
        elif dd_idx is not None and dd_idx < len(row):
            dob = normalize_dob(row.iloc[dd_idx])

        raw_sl = get_cell(row, "sl_no")
        sl_digits = re.sub(r"\D", "", raw_sl)
        if sl_digits:
            roll_no = int(sl_digits)
            if roll_no >= next_auto_roll:
                next_auto_roll = roll_no + 1
        else:
            roll_no = next_auto_roll
            next_auto_roll += 1

        students.append(
            {
                "class_name": "10th",
                "roll_no": roll_no,
                "student_name": student_name,
                "dob": dob,
                "aadhaar_no": clean_aadhaar(get_cell(row, "aadhaar_no")),
                "father_name": get_cell(row, "father_name"),
                "mother_name": get_cell(row, "mother_name"),
                "source_file": filepath.name,
            }
        )

    return students, metadata


def parse_teachers_file(filepath: Path) -> list[dict[str, Any]]:
    """
    Parse the Teachers Excel file (Sheet1).
    Maps flexible headers including optional future columns (Aadhaar, Experience).
    """
    with pd.ExcelFile(filepath, engine="openpyxl") as xl:
        sheet_name = "Sheet1" if "Sheet1" in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sheet_name, dtype=object)

    col_map = {normalize_header(c): c for c in df.columns if normalize_header(c)}

    name_col = find_column(col_map, ["name of the teacher", "teacher name", "name"])
    class_col = find_column(col_map, ["class", "classes teaching", "assigned class", "classes"])
    pos_col = find_column(col_map, ["position", "subject position", "subject", "designation"])
    aadhaar_col = find_column(col_map, ["aadhaar no", "aadhar no", "aadhaar number", "aadhar number", "aadhaar", "aadhar"])
    exp_col = find_column(col_map, ["experience", "exp", "years of experience"])

    teachers: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        teacher_name = clean_text(row[name_col]) if name_col else ""
        if not teacher_name:
            continue

        aadhaar_val = clean_aadhaar(row[aadhaar_col]) if aadhaar_col else ""
        exp_val = clean_text(row[exp_col]) if exp_col else ""

        teachers.append(
            {
                "teacher_name": teacher_name,
                "classes_teaching": clean_text(row[class_col]) if class_col else "",
                "subject_position": clean_text(row[pos_col]) if pos_col else "",
                "aadhaar_no": aadhaar_val if aadhaar_val else None,
                "experience": exp_val if exp_val else None,
                "source_file": filepath.name,
            }
        )

    return teachers


# ---------------------------------------------------------------------------
# Full Database Re-Sync Orchestrator
# ---------------------------------------------------------------------------

def sync_all_excel_files(uploads_dir: str, db_path: str) -> dict[str, Any]:
    """
    Scan uploads_dir for all .xlsx files, parse students/teachers/school metadata,
    and cleanly rebuild the SQLite tables.

    Preserves any admin-edited fields in school_info (such as custom district/address,
    qualification, or Aadhaar masking preference) while refreshing extracted fields
    from the 10th class master sheet if present.
    """
    init_db(db_path)
    upload_path = Path(uploads_dir)
    upload_path.mkdir(parents=True, exist_ok=True)

    xlsx_files = sorted(
        [
            f for f in upload_path.iterdir()
            if f.is_file() and f.suffix.lower() in {".xlsx", ".xls"} and not f.name.startswith("~$")
        ],
        key=lambda p: p.name.lower(),
    )

    all_students: list[dict[str, Any]] = []
    all_teachers: list[dict[str, Any]] = []
    extracted_meta: dict[str, str] = {}
    file_reports: list[dict[str, Any]] = []
    errors: list[str] = []

    for fpath in xlsx_files:
        try:
            ftype = detect_file_type(fpath)
            if ftype == "tenth_master":
                rows, meta = parse_tenth_master_file(fpath)
                all_students.extend(rows)
                if meta:
                    extracted_meta = meta
                file_reports.append(
                    {"filename": fpath.name, "type": "10th Master Sheet", "records": len(rows)}
                )
            elif ftype == "teachers":
                rows = parse_teachers_file(fpath)
                all_teachers.extend(rows)
                file_reports.append(
                    {"filename": fpath.name, "type": "Teachers", "records": len(rows)}
                )
            else:
                rows = parse_standard_students_file(fpath)
                all_students.extend(rows)
                inferred = rows[0]["class_name"] if rows else infer_class_from_filename(fpath.name)
                file_reports.append(
                    {"filename": fpath.name, "type": f"Students ({inferred})", "records": len(rows)}
                )
        except Exception as exc:
            errors.append(f"{fpath.name}: {exc}")

    # Write cleanly to SQLite in a single transaction
    conn = get_db_connection(db_path)
    timestamp = datetime.now().strftime("%d/%m/%Y %I:%M %p")
    try:
        conn.execute("DELETE FROM students")
        conn.execute("DELETE FROM teachers")

        if all_students:
            conn.executemany(
                """
                INSERT INTO students (
                    class_name, roll_no, student_name, dob,
                    aadhaar_no, father_name, mother_name, source_file
                ) VALUES (
                    :class_name, :roll_no, :student_name, :dob,
                    :aadhaar_no, :father_name, :mother_name, :source_file
                )
                """,
                all_students,
            )

        if all_teachers:
            conn.executemany(
                """
                INSERT INTO teachers (
                    teacher_name, classes_teaching, subject_position,
                    aadhaar_no, experience, source_file
                ) VALUES (
                    :teacher_name, :classes_teaching, :subject_position,
                    :aadhaar_no, :experience, :source_file
                )
                """,
                all_teachers,
            )

        # Update school_info metadata from 10th master sheet (keeping admin overrides intact)
        current_info = conn.execute("SELECT * FROM school_info WHERE id = 1").fetchone()
        if extracted_meta:
            school_name = extracted_meta.get("school_name") or current_info["school_name"]
            # Preserve custom district/address if admin already customized it away from blank/generic
            existing_dist = (current_info["district"] or "").strip()
            district = existing_dist if existing_dist else extracted_meta.get("district", "Eluru District, Jangareddygudem")
            udise_code = extracted_meta.get("udise_code") or current_info["udise_code"]
            principal_name = extracted_meta.get("principal_name") or current_info["principal_name"]
            principal_phone = extracted_meta.get("principal_phone") or current_info["principal_phone"]
            email = extracted_meta.get("email") or current_info["email"]

            conn.execute(
                """
                UPDATE school_info
                SET school_name = ?,
                    district = ?,
                    udise_code = ?,
                    principal_name = ?,
                    principal_phone = ?,
                    email = ?,
                    updated_at = ?
                WHERE id = 1
                """,
                (school_name, district, udise_code, principal_name, principal_phone, email, timestamp),
            )
        else:
            conn.execute("UPDATE school_info SET updated_at = ? WHERE id = 1", (timestamp,))

        conn.commit()
    finally:
        conn.close()

    return {
        "files_processed": len(file_reports),
        "student_count": len(all_students),
        "teacher_count": len(all_teachers),
        "file_reports": file_reports,
        "errors": errors,
        "updated_at": timestamp,
    }
