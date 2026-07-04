"""
Data Reconciliation Checker
----------------------------
Compares two HRIS/ERP exports of the same employee master data (e.g. a
"Legacy System Export" vs a "New System Export") and reports discrepancies
before go-live: records missing from either side, records with mismatched
field values, and duplicate EmployeeIDs within a single file.

Usage:
    python reconcile.py legacy_export.csv new_system_export.csv [-o reconciliation_report.xlsx]
"""

import argparse
import sys
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

KEY = "EmployeeID"
COMPARE_FIELDS = ["FullName", "Department", "ManagerID", "EmploymentStatus", "StartDate"]

RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
HEADER_FILL = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)


# ---------------------------------------------------------------------------
# Loading & duplicate detection
# ---------------------------------------------------------------------------

def load_export(path):
    """Load a single export CSV, normalizing whitespace so formatting noise
    (e.g. stray spaces) doesn't get flagged as a false-positive mismatch."""
    df = pd.read_csv(path, dtype=str, keep_default_na=False)
    df.columns = [c.strip() for c in df.columns]
    for col in df.columns:
        df[col] = df[col].str.strip()
    return df


def split_duplicates(df, source_name):
    """Return (deduped_df, duplicate_rows_df). Duplicates are flagged as their
    own issue category; the first occurrence of each EmployeeID is kept for
    the matching step so one bad row doesn't multiply into cascading errors."""
    dupe_mask = df.duplicated(subset=KEY, keep=False)
    duplicate_rows = df[dupe_mask].copy()
    duplicate_rows.insert(0, "Source", source_name)

    deduped = df.drop_duplicates(subset=KEY, keep="first").reset_index(drop=True)
    return deduped, duplicate_rows


# ---------------------------------------------------------------------------
# Reconciliation
# ---------------------------------------------------------------------------

def reconcile(legacy_df, new_df):
    """Match records on EmployeeID and classify every ID into exactly one of:
    only-in-legacy, only-in-new, or common (further checked field-by-field)."""
    legacy_ids = set(legacy_df[KEY])
    new_ids = set(new_df[KEY])

    only_legacy_ids = legacy_ids - new_ids
    only_new_ids = new_ids - legacy_ids
    common_ids = legacy_ids & new_ids

    missing_records = []
    for emp_id in sorted(only_legacy_ids):
        row = legacy_df.loc[legacy_df[KEY] == emp_id].iloc[0]
        missing_records.append({
            "EmployeeID": emp_id,
            "MissingFrom": "New System",
            "FoundIn": "Legacy",
            "FullName": row["FullName"],
            "Department": row["Department"],
            "EmploymentStatus": row["EmploymentStatus"],
        })
    for emp_id in sorted(only_new_ids):
        row = new_df.loc[new_df[KEY] == emp_id].iloc[0]
        missing_records.append({
            "EmployeeID": emp_id,
            "MissingFrom": "Legacy",
            "FoundIn": "New System",
            "FullName": row["FullName"],
            "Department": row["Department"],
            "EmploymentStatus": row["EmploymentStatus"],
        })

    mismatches = []
    clean_match_count = 0
    legacy_indexed = legacy_df.set_index(KEY)
    new_indexed = new_df.set_index(KEY)

    for emp_id in sorted(common_ids):
        legacy_row = legacy_indexed.loc[emp_id]
        new_row = new_indexed.loc[emp_id]
        row_had_mismatch = False
        for field in COMPARE_FIELDS:
            legacy_val = legacy_row[field]
            new_val = new_row[field]
            if legacy_val != new_val:
                row_had_mismatch = True
                mismatches.append({
                    "EmployeeID": emp_id,
                    "Field": field,
                    "LegacyValue": legacy_val,
                    "NewSystemValue": new_val,
                })
        if not row_had_mismatch:
            clean_match_count += 1

    return {
        "only_legacy_ids": only_legacy_ids,
        "only_new_ids": only_new_ids,
        "common_ids": common_ids,
        "missing_records": missing_records,
        "mismatches": mismatches,
        "clean_match_count": clean_match_count,
    }


def build_summary(legacy_df, new_df, legacy_dupes, new_dupes, result):
    total_common = len(result["common_ids"])
    total_compared = len(set(legacy_df[KEY]) | set(new_df[KEY]))
    mismatched_ids = len({m["EmployeeID"] for m in result["mismatches"]})
    pct_clean = (result["clean_match_count"] / total_common * 100) if total_common else 0.0

    return [
        ("Legacy records (raw rows)", len(legacy_df) + len(legacy_dupes)),
        ("New system records (raw rows)", len(new_df) + len(new_dupes)),
        ("Unique EmployeeIDs compared", total_compared),
        ("Records matched on EmployeeID (both systems)", total_common),
        ("Clean matches (no field differences)", result["clean_match_count"]),
        ("% matched cleanly", round(pct_clean, 1)),
        ("Records with mismatched fields", mismatched_ids),
        ("Total field-level mismatches", len(result["mismatches"])),
        ("Records missing from New System (legacy only)", len(result["only_legacy_ids"])),
        ("Records missing from Legacy (new system only)", len(result["only_new_ids"])),
        ("Duplicate EmployeeIDs in legacy file", len(set(legacy_dupes[KEY])) if len(legacy_dupes) else 0),
        ("Duplicate EmployeeIDs in new system file", len(set(new_dupes[KEY])) if len(new_dupes) else 0),
    ]


# ---------------------------------------------------------------------------
# Excel report
# ---------------------------------------------------------------------------

def _style_header_row(ws, row=1):
    for cell in ws[row]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")


def _autofit_columns(ws, min_width=10, max_width=45):
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=0)
        letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[letter].width = min(max(length + 2, min_width), max_width)


def write_summary_sheet(wb, summary_rows, legacy_path, new_path):
    ws = wb.active
    ws.title = "Summary"
    ws.append(["HRIS Data Reconciliation Report"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"])
    ws.append([f"Legacy file: {legacy_path}"])
    ws.append([f"New system file: {new_path}"])
    ws.append([])
    header_row_idx = ws.max_row + 1
    ws.append(["Metric", "Value"])
    for label, value in summary_rows:
        ws.append([label, value])
    _style_header_row(ws, row=header_row_idx)
    _autofit_columns(ws)


def write_mismatches_sheet(wb, mismatches):
    ws = wb.create_sheet("Mismatches")
    ws.append(["EmployeeID", "Field", "Legacy Value", "New System Value"])
    _style_header_row(ws)
    for m in mismatches:
        ws.append([m["EmployeeID"], m["Field"], m["LegacyValue"], m["NewSystemValue"]])
    # Highlight the two differing value cells (columns C and D) on every data row
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=3).fill = RED_FILL
        ws.cell(row=row, column=4).fill = RED_FILL
    _autofit_columns(ws)
    if ws.max_row > 1:
        ws.auto_filter.ref = f"A1:D{ws.max_row}"


def write_missing_records_sheet(wb, missing_records):
    ws = wb.create_sheet("Missing Records")
    columns = ["EmployeeID", "MissingFrom", "FoundIn", "FullName", "Department", "EmploymentStatus"]
    ws.append(["EmployeeID", "Missing From", "Found In (source system)", "FullName", "Department", "EmploymentStatus"])
    _style_header_row(ws)
    for rec in missing_records:
        ws.append([rec[c] for c in columns])
        ws.cell(row=ws.max_row, column=1).fill = RED_FILL
    _autofit_columns(ws)
    if ws.max_row > 1:
        ws.auto_filter.ref = f"A1:F{ws.max_row}"


def write_duplicates_sheet(wb, legacy_dupes, new_dupes):
    if legacy_dupes.empty and new_dupes.empty:
        return
    ws = wb.create_sheet("Duplicate IDs")
    columns = ["Source", KEY] + COMPARE_FIELDS
    ws.append(columns)
    _style_header_row(ws)
    for df in (legacy_dupes, new_dupes):
        for _, row in df.iterrows():
            ws.append([row[c] for c in columns])
            ws.cell(row=ws.max_row, column=2).fill = RED_FILL
    _autofit_columns(ws)


def write_report(output_path, legacy_path, new_path, legacy_df, new_df,
                  legacy_dupes, new_dupes, result, summary_rows):
    wb = Workbook()
    write_summary_sheet(wb, summary_rows, legacy_path, new_path)
    write_mismatches_sheet(wb, result["mismatches"])
    write_missing_records_sheet(wb, result["missing_records"])
    write_duplicates_sheet(wb, legacy_dupes, new_dupes)
    wb.save(output_path)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Reconcile two HRIS/ERP employee master data exports on EmployeeID."
    )
    parser.add_argument("legacy_csv", help="Path to the legacy system export CSV")
    parser.add_argument("new_system_csv", help="Path to the new system export CSV")
    parser.add_argument(
        "-o", "--output", default="reconciliation_report.xlsx",
        help="Output Excel report path (default: reconciliation_report.xlsx)",
    )
    args = parser.parse_args(argv)

    legacy_raw = load_export(args.legacy_csv)
    new_raw = load_export(args.new_system_csv)

    legacy_df, legacy_dupes = split_duplicates(legacy_raw, "Legacy")
    new_df, new_dupes = split_duplicates(new_raw, "New System")

    result = reconcile(legacy_df, new_df)
    summary_rows = build_summary(legacy_df, new_df, legacy_dupes, new_dupes, result)

    write_report(
        args.output, args.legacy_csv, args.new_system_csv,
        legacy_df, new_df, legacy_dupes, new_dupes, result, summary_rows,
    )

    print(f"Reconciliation complete. Report written to {args.output}")
    for label, value in summary_rows:
        print(f"  {label}: {value}")


if __name__ == "__main__":
    sys.exit(main())
