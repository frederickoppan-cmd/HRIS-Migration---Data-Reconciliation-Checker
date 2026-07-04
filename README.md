# HRIS Migration — Data Reconciliation Checker

A small Python/pandas tool that simulates a real HRIS/ERP migration reconciliation:
comparing a "Legacy System Export" against a "New System Export" of the same
employee master data to catch discrepancies before go-live.

## What it checks

Matching on `EmployeeID`, the tool flags:

- **Missing records** — an EmployeeID present in one export but not the other
- **Field mismatches** — same EmployeeID in both exports, but `FullName`,
  `Department`, `ManagerID`, `EmploymentStatus`, or `StartDate` differs
- **Duplicate EmployeeIDs** — the same ID appearing more than once within a
  single file

## Files

- `generate_sample_data.py` — builds `legacy_export.csv` and
  `new_system_export.csv`, 50 employees with intentional discrepancies
  seeded in (missing records on both sides, field mismatches, duplicate IDs,
  and name-formatting differences like "John Smith" vs "Smith, John")
- `reconcile.py` — the reconciliation CLI
- `requirements.txt` — `pandas`, `openpyxl`

## Usage

```bash
pip install -r requirements.txt

# (optional) regenerate the sample CSVs
python generate_sample_data.py

# run the reconciliation
python reconcile.py legacy_export.csv new_system_export.csv
```

This produces `reconciliation_report.xlsx` with four tabs:

- **Summary** — headline stats (records compared, % matched cleanly, issue counts)
- **Mismatches** — EmployeeID, field, legacy value, new system value (mismatched cells highlighted red)
- **Missing Records** — records found on only one side
- **Duplicate IDs** — EmployeeIDs that appear more than once in a single source file

Optional flag: `-o/--output` to change the report filename (default
`reconciliation_report.xlsx`).
