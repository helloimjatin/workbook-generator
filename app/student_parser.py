"""Safe parser for CSV and XLSX student enrollment lists."""

import csv
from io import BytesIO, StringIO
from pathlib import Path
import re
import openpyxl

from app.config import ALLOWED_UPLOAD_EXTENSIONS, MAX_STUDENTS, MAX_UPLOAD_BYTES

HEADER_KEYWORDS = ("enrollment", "enrol", "roll", "student id", "student_id", "reg")
SR_NO_HEADERS = ("sr", "sr.no", "sr no", "s.no", "sno", "index", "#")


def sanitize_filename(filename: str) -> str:
    """Return a safe filename stripped of directory traversal and special characters."""
    base = Path(filename or "upload").name
    cleaned = re.sub(r"[^A-Za-z0-9._-]", "_", base)
    return cleaned or "upload"


def _normalize_cell_value(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    text = str(val).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def _extract_from_rows(rows: list[list[object]]) -> list[str]:
    if not rows:
        return []

    # Detect header row and enrollment column
    start_row = 0
    target_col = 0
    first_row_lower = [_normalize_cell_value(c).lower() for c in rows[0]]

    for idx, cell_text in enumerate(first_row_lower):
        if any(k in cell_text for k in HEADER_KEYWORDS):
            target_col = idx
            start_row = 1
            break

    if start_row == 0 and len(first_row_lower) >= 2:
        # Check if col 0 looks like Sr.No header or sequential 1,2,3 and col 1 looks like enrollment
        if any(first_row_lower[0].startswith(s) for s in SR_NO_HEADERS):
            target_col = 1
            start_row = 1
        elif first_row_lower[0] == "1" and len(_normalize_cell_value(rows[0][1])) >= 5:
            target_col = 1

    extracted: list[str] = []
    for row in rows[start_row:]:
        if target_col < len(row):
            val = _normalize_cell_value(row[target_col])
            if val and not any(k in val.lower() for k in HEADER_KEYWORDS):
                extracted.append(val)
    return extracted


def parse_student_file(filename: str, content: bytes) -> dict[str, object]:
    """Parse uploaded CSV or XLSX bytes into clean student enrollment strings."""
    safe_name = sanitize_filename(filename)
    ext = Path(safe_name).suffix.lower()
    if ext not in ALLOWED_UPLOAD_EXTENSIONS:
        raise ValueError("Only .csv and .xlsx files are supported.")
    if len(content) == 0:
        raise ValueError("Uploaded file is empty.")
    if len(content) > MAX_UPLOAD_BYTES:
        raise ValueError("Uploaded file exceeds the 2 MB size limit.")

    rows: list[list[object]] = []
    if ext == ".csv":
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("latin-1")
        reader = csv.reader(StringIO(text))
        for row in reader:
            if any(c.strip() for c in row):
                rows.append(list(row))
    else:
        wb = openpyxl.load_workbook(BytesIO(content), read_only=True, data_only=True)
        try:
            ws = wb.active
            for row in ws.iter_rows(values_only=True):
                if any(c is not None and str(c).strip() != "" for c in row):
                    rows.append(list(row))
        finally:
            wb.close()

    raw_enrollments = _extract_from_rows(rows)
    if len(raw_enrollments) > MAX_STUDENTS:
        raise ValueError(f"Student list exceeds maximum supported limit of {MAX_STUDENTS} students.")

    seen: set[str] = set()
    unique: list[str] = []
    dups = 0
    for enr in raw_enrollments:
        key = enr.upper()
        if key in seen:
            dups += 1
        else:
            seen.add(key)
            unique.append(enr)

    return {
        "filename": safe_name,
        "enrollments": unique,
        "total_parsed": len(raw_enrollments),
        "duplicates_removed": dups,
    }
