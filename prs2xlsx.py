import re
import sys
from pathlib import Path
from typing import List, Dict, Optional

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


EXPECTED_COLUMNS = [
    "#",
    "PR ID",
    "Title",
    "Description",
    "Priority",
    "Justification",
    "Safety Level",
    "Safety Random Level",
    "Security Level",
    "Notes",
    "Workflow State",
]

HEADER_ALIASES = {
    "#": ["#", "no", "num", "number"],
    "PR ID": ["pr id", "prid", "pr", "id"],
    "Title": ["title"],
    "Description": ["description", "desc"],
    "Priority": ["priority"],
    "Justification": ["justification", "reason"],
    "Safety Level": ["safety level"],
    "Safety Random Level": ["safety random level", "safety rand level"],
    "Security Level": ["security level"],
    "Notes": ["notes", "note"],
    "Workflow State": ["workflow state", "state", "workflow"],
}


def normalize_text(value: Optional[str]) -> str:
    if value is None:
        return ""
    value = str(value)
    value = value.replace("\r", " ").replace("\n", " ")
    value = re.sub(r"\s+", " ", value).strip()
    return value


def canonicalize_header(text: str) -> str:
    text = normalize_text(text).lower()
    text = re.sub(r"[:\-_/]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()

    for canonical, aliases in HEADER_ALIASES.items():
        if text in aliases:
            return canonical

    return text


def row_is_empty(row: List[Optional[str]]) -> bool:
    return all(normalize_text(c) == "" for c in row)


def row_looks_like_header(row: List[Optional[str]]) -> bool:
    normalized = [canonicalize_header(c) for c in row if normalize_text(c)]
    if not normalized:
        return False

    match_count = 0
    for item in normalized:
        for col in EXPECTED_COLUMNS:
            if item == col:
                match_count += 1
                break
            if item == col.lower():
                match_count += 1
                break

    return match_count >= 3


def build_column_mapping(header_row: List[Optional[str]]) -> Dict[int, str]:
    mapping = {}
    for i, cell in enumerate(header_row):
        canon = canonicalize_header(cell)
        for target in EXPECTED_COLUMNS:
            if canon == target or canon == target.lower():
                mapping[i] = target
                break
    return mapping


def normalize_row(raw_row: List[Optional[str]], mapping: Dict[int, str]) -> Dict[str, str]:
    row = {col: "" for col in EXPECTED_COLUMNS}
    for i, val in enumerate(raw_row):
        if i in mapping:
            row[mapping[i]] = normalize_text(val)
    return row


def is_real_data_row(row: Dict[str, str]) -> bool:
    important = ["#", "PR ID", "Title", "Description", "Workflow State"]
    return any(row[col] for col in important)


def merge_continuation_row(base: Dict[str, str], extra: Dict[str, str]) -> Dict[str, str]:
    for col in EXPECTED_COLUMNS:
        if extra[col]:
            if base[col]:
                base[col] += " " + extra[col]
            else:
                base[col] = extra[col]
    return base


def looks_like_new_record(row: Dict[str, str]) -> bool:
    return bool(row["#"] or row["PR ID"] or row["Title"])


def extract_all_tables(pdf_path: str) -> List[List[List[Optional[str]]]]:
    all_tables = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            # First try default extraction, which often works better
            tables = page.extract_tables()

            # Fallback with explicit settings if needed
            if not tables:
                tables = page.extract_tables(
                    table_settings={
                        "vertical_strategy": "lines",
                        "horizontal_strategy": "lines",
                        "intersection_tolerance": 5,
                        "snap_tolerance": 3,
                        "join_tolerance": 3,
                    }
                )

            print(f"[INFO] Page {page_num}: found {len(tables)} table(s)")

            for t_idx, table in enumerate(tables, start=1):
                if table:
                    print(f"[INFO]   Table {t_idx}: {len(table)} row(s)")
                    all_tables.append(table)

    return all_tables


def extract_records_from_pdf(pdf_path: str) -> List[Dict[str, str]]:
    tables = extract_all_tables(pdf_path)
    all_records = []

    for t_idx, table in enumerate(tables, start=1):
        if not table or len(table) < 2:
            continue

        header_index = None
        for i, row in enumerate(table[:5]):
            if row and row_looks_like_header(row):
                header_index = i
                break

        if header_index is None:
            print(f"[WARN] Table {t_idx}: no header found, skipped")
            continue

        mapping = build_column_mapping(table[header_index])
        print(f"[INFO] Table {t_idx}: mapped columns = {mapping}")

        if len(mapping) < 4:
            print(f"[WARN] Table {t_idx}: too few mapped columns, skipped")
            continue

        pending_record = None

        for raw_row in table[header_index + 1:]:
            if not raw_row or row_is_empty(raw_row):
                continue

            if row_looks_like_header(raw_row):
                continue

            row = normalize_row(raw_row, mapping)

            if not any(row.values()):
                continue

            if pending_record is None:
                if is_real_data_row(row):
                    pending_record = row
                continue

            if looks_like_new_record(row):
                all_records.append(pending_record)
                pending_record = row
            else:
                pending_record = merge_continuation_row(pending_record, row)

        if pending_record is not None:
            all_records.append(pending_record)

    print(f"[INFO] Total extracted records: {len(all_records)}")
    return all_records


def write_xlsx(records: List[Dict[str, str]], output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "PRs"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(border_style="thin", color="D9D9D9")

    for col_idx, col_name in enumerate(EXPECTED_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for row_idx, record in enumerate(records, start=2):
        for col_idx, col_name in enumerate(EXPECTED_COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=record.get(col_name, ""))
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    widths = {
        "A": 6,   # #
        "B": 12,  # PR ID
        "C": 20,  # Title
        "D": 40,  # Description
        "E": 12,  # Priority
        "F": 28,  # Justification
        "G": 14,  # Safety Level
        "H": 20,  # Safety Random Level
        "I": 14,  # Security Level
        "J": 24,  # Notes
        "K": 18,  # Workflow State
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    ws.freeze_panes = "A2"
    wb.save(output_path)


def main():
    if len(sys.argv) != 3:
        print("Usage: python prs2xlsx.py input.pdf output.xlsx")
        sys.exit(1)

    input_pdf = sys.argv[1]
    output_xlsx = sys.argv[2]

    if not Path(input_pdf).exists():
        print(f"Error: PDF not found: {input_pdf}")
        sys.exit(1)

    records = extract_records_from_pdf(input_pdf)

    if not records:
        print("[ERROR] No records extracted from PDF.")
        print("[TIP] The PDF may not contain machine-readable tables, or table detection failed.")
        sys.exit(2)

    write_xlsx(records, output_xlsx)
    print(f"[INFO] Wrote {len(records)} rows to {output_xlsx}")


if __name__ == "__main__":
    main()