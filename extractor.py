#!/usr/bin/env python3
"""Zero-dependency Excel (.xlsx) & CSV recipient extractor with strict row-to-column binding.

Guarantees no mismatching between email, {{name}}, and other fields:
- Parses .xlsx XML using explicit cell coordinates (e.g., B5, D5) so sparse/empty cells
  never shift columns left.
- Preserves the exact Excel sheet name and 1-based row number on every record.
- Detects duplicate/ambiguous headers, invalid emails, and conflicting duplicate emails
  (same email mapped to different names).
- Computes a deterministic SHA-256 fingerprint per row for end-to-end auditability.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

EMAIL_RE = re.compile(r"^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$")
ANGLE_EMAIL_RE = re.compile(r"<([^<>]+)>")
CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)$")
NON_ALNUM_RE = re.compile(r"[^a-z0-9]+")
INVISIBLE_CHARS = ("\ufeff", "\u200b", "\u200c", "\u200d", "\u00a0")

EMAIL_HEADER_HINTS = (
    "email",
    "e_mail",
    "email_address",
    "email_id",
    "mail",
    "mail_id",
    "contact_email",
    "recipient_email",
    "work_email",
)
NAME_HEADER_HINTS = (
    "name",
    "full_name",
    "recipient_name",
    "contact_name",
    "customer_name",
    "student_name",
    "employee_name",
    "member_name",
    "person_name",
    "display_name",
)
FIRST_NAME_HINTS = ("first_name", "fname", "given_name", "first")
LAST_NAME_HINTS = ("last_name", "lname", "surname", "family_name", "last")

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


@dataclass(frozen=True)
class RecipientRecord:
    sheet: str
    row_number: int
    email: str
    name: str
    fields: Dict[str, str]
    row_hash: str


@dataclass
class Issue:
    sheet: str
    row_number: int
    kind: str  # INVALID_EMAIL | MISSING_EMAIL | DUPLICATE | CONFLICT | MISSING_NAME | MULTI_EMAIL
    email: str
    name: str
    detail: str


@dataclass
class ExtractionResult:
    source_path: str
    sheet_name: str
    header_row: int
    headers: List[str]
    email_column: str
    name_column: Optional[str]
    combined_name_from: Optional[Tuple[str, str]]
    records: List[RecipientRecord] = field(default_factory=list)
    issues: List[Issue] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


def clean_text(value: object) -> str:
    """Normalize whitespace and strip invisible Unicode characters."""
    if value is None:
        return ""
    s = str(value)
    for ch in INVISIBLE_CHARS:
        s = s.replace(ch, " " if ch == "\u00a0" else "")
    s = s.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", s).strip()


def normalize_header(raw: str, index: int, used: Dict[str, int]) -> str:
    """Convert an Excel column header into a unique, safe template variable name."""
    cleaned = clean_text(raw).lower()
    slug = NON_ALNUM_RE.sub("_", cleaned).strip("_")
    if not slug:
        slug = f"col_{index + 1}"
    if slug[0].isdigit():
        slug = f"col_{slug}"
    if slug in used:
        used[slug] += 1
        unique = f"{slug}_{used[slug]}"
    else:
        used[slug] = 1
        unique = slug
    return unique


def col_letters_to_index(letters: str) -> int:
    """Convert Excel column letters (A, B, ..., Z, AA, ...) to 0-based index."""
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def index_to_col_letters(idx: int) -> str:
    """Convert 0-based column index to Excel column letters."""
    result: List[str] = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result.append(chr(ord("A") + rem))
    return "".join(reversed(result))


def compute_row_hash(sheet: str, row_number: int, email: str, name: str) -> str:
    """Deterministic short SHA-256 fingerprint for verifying row identity."""
    payload = f"{sheet}|{row_number}|{email.lower()}|{name}".encode("utf-8")
    return hashlib.sha256(payload).hexdigest()[:12]


def extract_email_from_cell(raw: str) -> Tuple[str, Optional[str]]:
    """Return (normalized_email, error_kind_or_none) from a raw cell value."""
    s = clean_text(raw)
    if not s:
        return "", "MISSING_EMAIL"
    if s.lower().startswith("mailto:"):
        s = s[7:].strip()
    angle_match = ANGLE_EMAIL_RE.search(s)
    if angle_match:
        s = angle_match.group(1).strip()

    # Detect accidental multi-email cells
    if any(sep in s for sep in (";", ",")) and s.count("@") >= 2:
        return s, "MULTI_EMAIL"
    if s.count("@") >= 2 and " " in s:
        return s, "MULTI_EMAIL"

    s = s.strip(" <>\"'")
    if not EMAIL_RE.match(s):
        return s, "INVALID_EMAIL"
    return s.lower(), None


def _parse_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    strings: List[str] = []
    with zf.open("xl/sharedStrings.xml") as f:
        root = ET.parse(f).getroot()
    for si in root.findall(f"{{{MAIN_NS}}}si"):
        parts = [t.text or "" for t in si.iter(f"{{{MAIN_NS}}}t")]
        strings.append("".join(parts))
    return strings


def _parse_workbook_sheets(zf: zipfile.ZipFile) -> List[Tuple[str, str]]:
    """Return list of (sheet_name, zip_path) in workbook tab order."""
    with zf.open("xl/workbook.xml") as f:
        wb_root = ET.parse(f).getroot()
    with zf.open("xl/_rels/workbook.xml.rels") as f:
        rels_root = ET.parse(f).getroot()

    rel_map: Dict[str, str] = {}
    for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
        rid = rel.attrib.get("Id", "")
        target = rel.attrib.get("Target", "")
        if target.startswith("/"):
            rel_map[rid] = target.lstrip("/")
        elif target.startswith("xl/"):
            rel_map[rid] = target
        else:
            rel_map[rid] = f"xl/{target}"

    sheets: List[Tuple[str, str]] = []
    for sheet_el in wb_root.iter(f"{{{MAIN_NS}}}sheet"):
        name = sheet_el.attrib.get("name", "")
        rid = sheet_el.attrib.get(f"{{{REL_NS}}}id", "")
        target = rel_map.get(rid, "")
        if name and target:
            sheets.append((name, target))
    return sheets


def list_excel_sheets(path: Path) -> List[str]:
    """List sheet names in an .xlsx workbook."""
    if path.suffix.lower() != ".xlsx":
        return [path.stem]
    with zipfile.ZipFile(path, "r") as zf:
        return [name for name, _ in _parse_workbook_sheets(zf)]


def _read_xlsx_rows(path: Path, sheet_name: Optional[str]) -> Tuple[str, List[Tuple[int, Dict[int, str]]]]:
    """Read an .xlsx sheet strictly by cell coordinate (row_number, {col_index: value})."""
    with zipfile.ZipFile(path, "r") as zf:
        sheets = _parse_workbook_sheets(zf)
        if not sheets:
            raise ValueError(f"No worksheets found in {path}")

        if sheet_name is None:
            chosen_name, chosen_path = sheets[0]
        else:
            matches = [s for s in sheets if s[0] == sheet_name]
            if not matches:
                # Case-insensitive fallback
                matches = [s for s in sheets if s[0].lower() == sheet_name.lower()]
            if not matches:
                available = ", ".join(s[0] for s in sheets)
                raise ValueError(f"Sheet '{sheet_name}' not found. Available sheets: {available}")
            chosen_name, chosen_path = matches[0]

        shared_strings = _parse_shared_strings(zf)

        with zf.open(chosen_path) as f:
            root = ET.parse(f).getroot()

        rows_out: List[Tuple[int, Dict[int, str]]] = []
        sheet_data = root.find(f"{{{MAIN_NS}}}sheetData")
        if sheet_data is None:
            return chosen_name, rows_out

        for row_el in sheet_data.findall(f"{{{MAIN_NS}}}row"):
            row_num_attr = row_el.attrib.get("r")
            row_num = int(row_num_attr) if row_num_attr and row_num_attr.isdigit() else (len(rows_out) + 1)
            row_cells: Dict[int, str] = {}
            fallback_col = 0

            for cell_el in row_el.findall(f"{{{MAIN_NS}}}c"):
                ref = cell_el.attrib.get("r", "")
                m = CELL_REF_RE.match(ref)
                if m:
                    col_idx = col_letters_to_index(m.group(1))
                    row_num = int(m.group(2))
                    fallback_col = col_idx + 1
                else:
                    col_idx = fallback_col
                    fallback_col += 1

                cell_type = cell_el.attrib.get("t", "")
                val_text = ""

                if cell_type == "inlineStr":
                    is_el = cell_el.find(f"{{{MAIN_NS}}}is")
                    if is_el is not None:
                        val_text = "".join(t.text or "" for t in is_el.iter(f"{{{MAIN_NS}}}t"))
                else:
                    v_el = cell_el.find(f"{{{MAIN_NS}}}v")
                    if v_el is not None and v_el.text is not None:
                        raw_v = v_el.text
                        if cell_type == "s":
                            s_idx = int(raw_v)
                            val_text = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                        elif cell_type == "b":
                            val_text = "TRUE" if raw_v == "1" else "FALSE"
                        else:
                            val_text = raw_v

                cleaned = clean_text(val_text)
                if cleaned != "":
                    row_cells[col_idx] = cleaned

            if row_cells:
                rows_out.append((row_num, row_cells))

        return chosen_name, rows_out


def _read_csv_rows(path: Path) -> Tuple[str, List[Tuple[int, Dict[int, str]]]]:
    """Read a CSV file into the same (row_number, {col_index: value}) representation."""
    rows_out: List[Tuple[int, Dict[int, str]]] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        for row_num, raw_row in enumerate(reader, start=1):
            cells = {i: clean_text(val) for i, val in enumerate(raw_row) if clean_text(val) != ""}
            if cells:
                rows_out.append((row_num, cells))
    return path.stem, rows_out


def _detect_header_row(rows: List[Tuple[int, Dict[int, str]]]) -> int:
    """Return the index (into rows) of the most likely header row."""
    best_idx = 0
    best_score = -1
    scan_limit = min(len(rows), 20)

    for i in range(scan_limit):
        _, cells = rows[i]
        values = [v.lower() for v in cells.values()]
        if not values:
            continue

        # Penalize rows that already look like data rows (contain actual email addresses)
        email_like_data = sum(1 for v in values if "@" in v and EMAIL_RE.match(v))
        header_hits = 0
        for v in values:
            slug = NON_ALNUM_RE.sub("_", v).strip("_")
            if slug in EMAIL_HEADER_HINTS or "email" in slug or "e_mail" in slug:
                header_hits += 5
            if slug in NAME_HEADER_HINTS or "name" in slug:
                header_hits += 3

        score = header_hits * 10 + len(values) - email_like_data * 20
        if score > best_score:
            best_score = score
            best_idx = i

    return best_idx


def _resolve_column_spec(
    spec: str,
    headers: Sequence[str],
    raw_headers: Sequence[str],
) -> Optional[str]:
    """Match a user-supplied column name or Excel letter (e.g. 'B') to a normalized header."""
    s = clean_text(spec)
    if not s:
        return None
    slug = NON_ALNUM_RE.sub("_", s.lower()).strip("_")

    # 1. Exact match against normalized header
    if slug in headers:
        return slug
    # 2. Case-insensitive match against raw header
    for raw, norm in zip(raw_headers, headers):
        if raw.lower() == s.lower():
            return norm
    # 3. Excel column letter (e.g. 'A', 'B', 'C')
    if s.isalpha() and len(s) <= 3:
        idx = col_letters_to_index(s)
        if 0 <= idx < len(headers):
            return headers[idx]
    return None


def _detect_email_column(
    headers: Sequence[str],
    data_rows: Sequence[Tuple[int, Dict[int, str]]],
) -> Optional[str]:
    """Auto-detect the email column using both header names and actual email match counts."""
    best_header: Optional[str] = None
    best_score = -1.0

    for col_idx, header in enumerate(headers):
        score = 0.0
        if header in EMAIL_HEADER_HINTS:
            score += 50.0
        elif "email" in header or "e_mail" in header:
            score += 35.0
        elif "mail" in header:
            score += 20.0

        valid_count = 0
        non_empty = 0
        for _, cells in data_rows[:200]:
            val = cells.get(col_idx, "")
            if val:
                non_empty += 1
                _, err = extract_email_from_cell(val)
                if err is None:
                    valid_count += 1

        if non_empty > 0:
            ratio = valid_count / non_empty
            score += ratio * 60.0 + min(valid_count, 20)

        if valid_count == 0 and score < 50.0:
            continue

        if score > best_score:
            best_score = score
            best_header = header

    return best_header


def _detect_name_column(
    headers: Sequence[str],
    email_col: str,
) -> Tuple[Optional[str], Optional[Tuple[str, str]]]:
    """Auto-detect the {{name}} column or (first_name, last_name) pair."""
    candidates = [h for h in headers if h != email_col]

    # Exact priority match
    for hint in NAME_HEADER_HINTS:
        if hint in candidates:
            return hint, None

    # Fuzzy match (avoid company_name if a better name exists)
    for h in candidates:
        if "name" in h and not any(bad in h for bad in ("company", "org", "file", "sheet", "user_name")):
            return h, None

    # Separate first + last name columns
    first = next((h for h in candidates if h in FIRST_NAME_HINTS), None)
    last = next((h for h in candidates if h in LAST_NAME_HINTS), None)
    if first and last:
        return None, (first, last)
    if first:
        return first, None

    return None, None


def extract_recipients(
    path: Path,
    sheet_name: Optional[str] = None,
    header_row: Optional[int] = None,
    email_column: Optional[str] = None,
    name_column: Optional[str] = None,
    allow_conflicts: bool = False,
) -> ExtractionResult:
    """Extract strictly row-bound recipients from an .xlsx or .csv file."""
    if not path.is_file():
        raise FileNotFoundError(f"Database file not found: {path}")

    ext = path.suffix.lower()
    if ext == ".xlsx":
        resolved_sheet, rows = _read_xlsx_rows(path, sheet_name)
    elif ext == ".csv":
        resolved_sheet, rows = _read_csv_rows(path)
    elif ext == ".xls":
        raise ValueError(
            "Legacy .xls format is not supported by the built-in extractor. "
            "Please save the file as .xlsx (or .csv) and run again."
        )
    else:
        raise ValueError(f"Unsupported file format '{ext}'. Use .xlsx or .csv.")

    if not rows:
        raise ValueError(f"No data found in '{resolved_sheet}' of {path}")

    if header_row is not None:
        matches = [i for i, (rnum, _) in enumerate(rows) if rnum == header_row]
        if not matches:
            raise ValueError(f"Header row {header_row} is empty or not found in '{resolved_sheet}'.")
        hdr_pos = matches[0]
    else:
        hdr_pos = _detect_header_row(rows)

    actual_header_row_num, header_cells = rows[hdr_pos]
    data_rows = rows[hdr_pos + 1 :]

    max_col = max(header_cells.keys())
    for _, cells in data_rows:
        if cells:
            max_col = max(max_col, max(cells.keys()))

    warnings: List[str] = []
    raw_headers: List[str] = []
    norm_headers: List[str] = []
    used: Dict[str, int] = {}

    for col_idx in range(max_col + 1):
        raw = header_cells.get(col_idx, "")
        raw_headers.append(raw)
        norm = normalize_header(raw, col_idx, used)
        if raw and used.get(NON_ALNUM_RE.sub("_", clean_text(raw).lower()).strip("_"), 0) > 1:
            warnings.append(
                f"Duplicate header '{raw}' at column {index_to_col_letters(col_idx)} renamed to '{norm}'."
            )
        norm_headers.append(norm)

    # Resolve email column
    if email_column:
        resolved_email_col = _resolve_column_spec(email_column, norm_headers, raw_headers)
        if not resolved_email_col:
            raise ValueError(
                f"Email column '{email_column}' not found. Available headers: {norm_headers}"
            )
    else:
        resolved_email_col = _detect_email_column(norm_headers, data_rows)
        if not resolved_email_col:
            raise ValueError(
                f"Could not auto-detect an email column in '{resolved_sheet}'. "
                f"Specify one with --email-column. Available headers: {norm_headers}"
            )

    email_col_idx = norm_headers.index(resolved_email_col)

    # Resolve name column
    resolved_name_col: Optional[str] = None
    combined_from: Optional[Tuple[str, str]] = None
    if name_column:
        resolved_name_col = _resolve_column_spec(name_column, norm_headers, raw_headers)
        if not resolved_name_col:
            raise ValueError(
                f"Name column '{name_column}' not found. Available headers: {norm_headers}"
            )
    else:
        resolved_name_col, combined_from = _detect_name_column(norm_headers, resolved_email_col)

    result = ExtractionResult(
        source_path=str(path),
        sheet_name=resolved_sheet,
        header_row=actual_header_row_num,
        headers=norm_headers,
        email_column=resolved_email_col,
        name_column=resolved_name_col,
        combined_name_from=combined_from,
        warnings=warnings,
    )

    seen_email_to_record: Dict[str, RecipientRecord] = {}
    conflicted_emails = set()

    for row_num, cells in data_rows:
        # Build row dict strictly keyed by normalized header from the exact column index
        fields: Dict[str, str] = {}
        for col_idx, norm in enumerate(norm_headers):
            fields[norm] = cells.get(col_idx, "")

        # Compute name strictly from THIS row
        if resolved_name_col:
            name_val = fields.get(resolved_name_col, "")
        elif combined_from:
            first_v = fields.get(combined_from[0], "")
            last_v = fields.get(combined_from[1], "")
            name_val = clean_text(f"{first_v} {last_v}")
        else:
            name_val = fields.get("name", "")

        # Always populate canonical {{email}} and {{name}} aliases without clobbering originals
        raw_email_val = cells.get(email_col_idx, "")
        email_val, email_err = extract_email_from_cell(raw_email_val)

        if email_err:
            result.issues.append(
                Issue(
                    sheet=resolved_sheet,
                    row_number=row_num,
                    kind=email_err,
                    email=raw_email_val,
                    name=name_val,
                    detail=f"Row {row_num}: {email_err.lower().replace('_', ' ')} ('{raw_email_val}')",
                )
            )
            continue

        fields["email"] = email_val
        if name_val or "name" not in fields:
            fields["name"] = name_val

        # Check duplicate / conflicting rows
        if email_val in seen_email_to_record:
            prev = seen_email_to_record[email_val]
            if prev.name.lower() != name_val.lower():
                result.issues.append(
                    Issue(
                        sheet=resolved_sheet,
                        row_number=row_num,
                        kind="CONFLICT",
                        email=email_val,
                        name=name_val,
                        detail=(
                            f"Email '{email_val}' appears on row {prev.row_number} "
                            f"(name='{prev.name}') AND row {row_num} (name='{name_val}')."
                        ),
                    )
                )
                if not allow_conflicts:
                    conflicted_emails.add(email_val)
            else:
                result.issues.append(
                    Issue(
                        sheet=resolved_sheet,
                        row_number=row_num,
                        kind="DUPLICATE",
                        email=email_val,
                        name=name_val,
                        detail=f"Duplicate of row {prev.row_number} (identical name).",
                    )
                )
            continue

        if not name_val:
            result.issues.append(
                Issue(
                    sheet=resolved_sheet,
                    row_number=row_num,
                    kind="MISSING_NAME",
                    email=email_val,
                    name="",
                    detail=f"Row {row_num}: email is valid but name is empty.",
                )
            )

        rec = RecipientRecord(
            sheet=resolved_sheet,
            row_number=row_num,
            email=email_val,
            name=name_val,
            fields=fields,
            row_hash=compute_row_hash(resolved_sheet, row_num, email_val, name_val),
        )
        seen_email_to_record[email_val] = rec
        result.records.append(rec)

    # Remove conflicted emails unless explicitly allowed, so we never send the wrong name
    if conflicted_emails:
        result.records = [r for r in result.records if r.email not in conflicted_emails]

    return result


def export_clean_csv(result: ExtractionResult, output_path: Path) -> None:
    """Export validated recipients with sheet, row_number, and row_hash to CSV."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    extra_cols = [h for h in result.headers if h not in ("email", "name")]
    fieldnames = ["_sheet", "_row_number", "_row_hash", "email", "name", *extra_cols]
    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for rec in result.records:
            row = {
                "_sheet": rec.sheet,
                "_row_number": rec.row_number,
                "_row_hash": rec.row_hash,
                "email": rec.email,
                "name": rec.name,
            }
            for col in extra_cols:
                row[col] = rec.fields.get(col, "")
            writer.writerow(row)


def export_issues_csv(result: ExtractionResult, output_path: Path) -> None:
    """Export all extraction issues (invalid, duplicate, conflict, missing name) to CSV."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["sheet", "row_number", "kind", "email", "name", "detail"])
        for issue in result.issues:
            writer.writerow([
                issue.sheet,
                issue.row_number,
                issue.kind,
                issue.email,
                issue.name,
                issue.detail,
            ])


def print_extraction_summary(result: ExtractionResult, sample_count: int = 5) -> None:
    """Print a clear human-readable summary of extracted columns and sample rows."""
    name_source = (
        f"'{result.name_column}'"
        if result.name_column
        else (
            f"'{result.combined_name_from[0]}' + '{result.combined_name_from[1]}'"
            if result.combined_name_from
            else "(none detected)"
        )
    )
    print(f"Database:      {result.source_path}")
    print(f"Sheet:         {result.sheet_name} (header row: {result.header_row})")
    print(f"Email column:  '{result.email_column}' -> {{{{email}}}}")
    print(f"Name column:   {name_source} -> {{{{name}}}}")
    print(f"All variables: {', '.join('{{' + h + '}}' for h in result.headers)}")
    print(f"Valid records: {len(result.records)}")

    if result.warnings:
        print("\nWarnings:")
        for w in result.warnings:
            print(f"  [!] {w}")

    if result.issues:
        counts: Dict[str, int] = {}
        for iss in result.issues:
            counts[iss.kind] = counts.get(iss.kind, 0) + 1
        summary = ", ".join(f"{k}={v}" for k, v in sorted(counts.items()))
        print(f"Issues found:  {len(result.issues)} ({summary})")
        for iss in result.issues[:10]:
            print(f"  [{iss.kind}] row {iss.row_number}: {iss.detail}")
        if len(result.issues) > 10:
            print(f"  ... and {len(result.issues) - 10} more (use --export-issues to view all).")

    if result.records and sample_count > 0:
        print(f"\nSample extracted rows (first {min(sample_count, len(result.records))}):")
        for rec in result.records[:sample_count]:
            print(
                f"  row {rec.row_number:>4} [{rec.row_hash}] | "
                f"email={rec.email} | name={rec.name!r}"
            )


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Extract & verify recipients from an Excel (.xlsx) or CSV database."
    )
    parser.add_argument("file", help="Path to .xlsx or .csv database file.")
    parser.add_argument("--list-sheets", action="store_true", help="List sheet names and exit.")
    parser.add_argument("--sheet", help="Worksheet name to read (default: first sheet).")
    parser.add_argument(
        "--header-row", type=int, help="1-based row number containing column headers."
    )
    parser.add_argument(
        "--email-column", help="Email column name or Excel letter (e.g. 'email' or 'B')."
    )
    parser.add_argument(
        "--name-column", help="Name column name or Excel letter (e.g. 'name' or 'A')."
    )
    parser.add_argument(
        "--allow-conflicts",
        action="store_true",
        help="Keep first occurrence when duplicate emails have different names.",
    )
    parser.add_argument("--export-clean", help="Write clean validated recipients to a CSV file.")
    parser.add_argument("--export-issues", help="Write skipped/flagged issues to a CSV file.")
    parser.add_argument(
        "--samples", type=int, default=10, help="Number of sample rows to display (default: 10)."
    )
    args = parser.parse_args()

    path = Path(args.file)
    if args.list_sheets:
        for idx, name in enumerate(list_excel_sheets(path), start=1):
            print(f"{idx}. {name}")
        return 0

    result = extract_recipients(
        path=path,
        sheet_name=args.sheet,
        header_row=args.header_row,
        email_column=args.email_column,
        name_column=args.name_column,
        allow_conflicts=args.allow_conflicts,
    )
    print_extraction_summary(result, sample_count=args.samples)

    if args.export_clean:
        out = Path(args.export_clean)
        export_clean_csv(result, out)
        print(f"\nExported clean recipients -> {out}")
    if args.export_issues:
        out = Path(args.export_issues)
        export_issues_csv(result, out)
        print(f"Exported issues report -> {out}")

    has_conflicts = any(iss.kind == "CONFLICT" for iss in result.issues)
    return 2 if (has_conflicts and not args.allow_conflicts) else 0


if __name__ == "__main__":
    raise SystemExit(main())
