"""
Generates two mock HRIS export CSVs (legacy_export.csv and new_system_export.csv)
with intentional discrepancies baked in, so reconcile.py has something to catch.

Run once to (re)create the sample data:
    python generate_sample_data.py
"""

import csv
import random
from datetime import date, timedelta

random.seed(42)  # deterministic output, so the demo is reproducible

DEPARTMENTS = ["Sales", "Engineering", "HR", "Finance", "Marketing", "Operations", "IT", "Legal"]
STATUSES = ["Active", "Terminated", "On Leave"]

# 50 (first, last) name pairs used to build FullName values
NAMES = [
    ("John", "Smith"), ("Maria", "Garcia"), ("David", "Johnson"), ("Linda", "Williams"),
    ("James", "Brown"), ("Patricia", "Jones"), ("Robert", "Miller"), ("Barbara", "Davis"),
    ("Michael", "Rodriguez"), ("Elizabeth", "Martinez"), ("William", "Hernandez"), ("Jennifer", "Lopez"),
    ("Richard", "Gonzalez"), ("Susan", "Wilson"), ("Joseph", "Anderson"), ("Jessica", "Thomas"),
    ("Thomas", "Taylor"), ("Sarah", "Moore"), ("Charles", "Jackson"), ("Karen", "Martin"),
    ("Christopher", "Lee"), ("Nancy", "Perez"), ("Daniel", "Thompson"), ("Lisa", "White"),
    ("Matthew", "Harris"), ("Betty", "Sanchez"), ("Anthony", "Clark"), ("Margaret", "Ramirez"),
    ("Mark", "Lewis"), ("Sandra", "Robinson"), ("Donald", "Walker"), ("Ashley", "Young"),
    ("Steven", "Allen"), ("Kimberly", "King"), ("Paul", "Wright"), ("Emily", "Scott"),
    ("Andrew", "Torres"), ("Donna", "Nguyen"), ("Joshua", "Hill"), ("Michelle", "Flores"),
    ("Kenneth", "Green"), ("Carol", "Adams"), ("Kevin", "Nelson"), ("Amanda", "Baker"),
    ("Brian", "Hall"), ("Melissa", "Rivera"), ("George", "Campbell"), ("Deborah", "Mitchell"),
    ("Edward", "Carter"), ("Stephanie", "Roberts"),
]

assert len(NAMES) == 50

START = date(2015, 1, 1)


def employee_id(n):
    return f"E{n:03d}"


def random_start_date():
    days_offset = random.randint(0, 3800)
    return (START + timedelta(days=days_offset)).isoformat()


def build_base_records():
    """Build the 50 'ground truth' employee records shared by both systems."""
    records = {}
    for i in range(1, 51):
        emp_id = employee_id(i)
        first, last = NAMES[i - 1]
        # managers are simply an earlier employee in the list; first 3 employees are top-level (no manager)
        manager_id = employee_id(random.randint(1, i - 1)) if i > 3 else ""
        records[emp_id] = {
            "EmployeeID": emp_id,
            "FullName": f"{first} {last}",
            "Department": random.choice(DEPARTMENTS),
            "ManagerID": manager_id,
            "EmploymentStatus": random.choice(STATUSES),
            "StartDate": random_start_date(),
        }
    return records


def main():
    base = build_base_records()

    legacy_rows = {emp_id: dict(rec) for emp_id, rec in base.items()}
    new_rows = {emp_id: dict(rec) for emp_id, rec in base.items()}

    # --- Missing records: present in legacy only (e.g. terminated & purged before new system load) ---
    for emp_id in ["E046", "E047"]:
        del new_rows[emp_id]

    # --- Missing records: present in new system only (e.g. new hires added after legacy extract) ---
    for emp_id in ["E048", "E049", "E050"]:
        del legacy_rows[emp_id]

    # --- Mismatched values: same EmployeeID, different field values between systems ---
    new_rows["E005"]["Department"] = "Finance"          # Department mismatch
    new_rows["E012"]["EmploymentStatus"] = "Terminated"  # Status mismatch
    new_rows["E020"]["ManagerID"] = "E002"               # ManagerID mismatch
    new_rows["E031"]["StartDate"] = "2021-06-15"         # StartDate mismatch
    new_rows["E040"]["Department"] = "Operations"        # Department mismatch (second one)

    # --- Near-duplicate name formatting: same person, "First Last" vs "Last, First" ---
    first, last = NAMES[38]  # E039
    new_rows["E039"]["FullName"] = f"{last}, {first}"
    first, last = NAMES[13]  # E014
    new_rows["E014"]["FullName"] = f"{last}, {first}"

    # --- Duplicate EmployeeIDs within a single file (data-entry duplicates) ---
    legacy_dupe = dict(legacy_rows["E010"])
    legacy_dupe["Department"] = "IT"  # slightly different, like a stale re-entry
    new_dupe = dict(new_rows["E025"])
    new_dupe["EmploymentStatus"] = "On Leave"

    fieldnames = ["EmployeeID", "FullName", "Department", "ManagerID", "EmploymentStatus", "StartDate"]

    def write_csv(path, rows_dict, extra_dupe_row=None):
        rows = list(rows_dict.values())
        if extra_dupe_row is not None:
            rows.append(extra_dupe_row)
        random.shuffle(rows)
        with open(path, "w", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)

    write_csv("legacy_export.csv", legacy_rows, extra_dupe_row=legacy_dupe)
    write_csv("new_system_export.csv", new_rows, extra_dupe_row=new_dupe)

    print(f"legacy_export.csv written: {len(legacy_rows) + 1} rows ({len(legacy_rows)} unique IDs + 1 duplicate)")
    print(f"new_system_export.csv written: {len(new_rows) + 1} rows ({len(new_rows)} unique IDs + 1 duplicate)")


if __name__ == "__main__":
    main()
