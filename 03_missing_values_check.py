
"""
VELOOP Task 02 - Step 3: Missing-Value Check 

Reads the raw workbook without modifying it.
Checks missing values and blank strings across all worksheets.
Classifies missing values as expected by design or as a problem.

Validates:
1. Worksheet coverage and duplicate worksheet mappings.
2. Duplicate column labels.
3. Missing values and blank strings.
4. Expected null counts against the Task 02 plan.
5. Key-column missing values.
6. Clean, issue and not-testable validation counts.
"""

import sys
import pandas as pd
from collections import Counter

PATH = "VELOOP_Simulated_User_Behavior_1000.xlsx"

EXPECTED_SHEETS = [
    "01_Users_1000",
    "02_Sessions",
    "03_Feature_Events",
    "04_Daily_Activity",
    "05_Task_Activity",
    "06_Milestones",
    "07_Feature_Usage",
    "08_Data_Dictionary",
    "09_README_Status",
    "10_Event_Data_Quality_Audit",
]

EXPECTED_NULLS = {
    ("01_Users_1000", "referral_source_detail"): 846,
    ("02_Sessions", "exit_feature"): 466,
    ("05_Task_Activity", "task_completed_at"): 4219,
    ("05_Task_Activity", "failure_reason"): 6275,
    ("06_Milestones", "session_id"): 40,
}

SHEET_KEYS = {
    "01_Users_1000": ["user_id"],
    "02_Sessions": ["session_id"],
    "03_Feature_Events": ["event_id"],
    "04_Daily_Activity": ["user_id", "activity_date"],
    "05_Task_Activity": ["activity_id"],
    "06_Milestones": ["user_id", "milestone_type"],
    "07_Feature_Usage": ["feature_name"],
    "08_Data_Dictionary": ["dataset", "field_name"],
    "09_README_Status": [],
    "10_Event_Data_Quality_Audit": ["event_id"],
}


def normalize_name(name):
    """Normalize a worksheet name for safe comparison."""
    return str(name).strip().casefold()


def resolve_sheet(name):
    """Match an actual worksheet to an expected worksheet."""

    key = normalize_name(name)

    for exp in EXPECTED_SHEETS:
        if key == normalize_name(exp):
            return exp

    return None


def clean_column_names(df):
    """Strip column labels and make duplicate labels unique."""

    raw = [str(c).strip() for c in df.columns]

    counts = Counter(raw)
    seen = Counter()
    out = []

    for col in raw:
        seen[col] += 1

        if counts[col] > 1:
            out.append(col + "__dup" + str(seen[col]))
        else:
            out.append(col)

    duplicates = sorted(
        col for col, count in counts.items() if count > 1
    )

    return out, duplicates


def count_blanks(series):
    """Count empty or whitespace-only strings."""

    if (
        pd.api.types.is_object_dtype(series.dtype)
        or pd.api.types.is_string_dtype(series.dtype)
    ):
        return int(
            (series.dropna().astype(str).str.strip() == "").sum()
        )

    return 0


def classify(sheet, column, nulls, blanks):

    expected = EXPECTED_NULLS.get((sheet, column))
    keys = SHEET_KEYS.get(sheet, [])

    if column in keys and (nulls > 0 or blanks > 0):
        return "DATA PROBLEM - missing key value"

    if expected is not None:

        if nulls == expected and blanks == 0:
            return "expected by design"

        if nulls != expected and blanks == 0:
            return "EXPECTED NULL COUNT DIFFERS"

        return "EXPECTED NULLS / BLANK STRINGS - REVIEW"

    if nulls > 0 or blanks > 0:
        return "UNEXPECTED - review"

    return "PASS"


def main(path=PATH, csv_path=None):

    sheets = pd.read_excel(path, sheet_name=None)

    print("Workbook:", path)
    print("Worksheets found:", len(sheets))

    canonical = {}
    missing_sheets = []
    unexpected_sheets = []

    for name in sheets:
        exp = resolve_sheet(name)

        if exp is None:
            unexpected_sheets.append(name)
        else:
            canonical[name] = exp

    mapping_counts = Counter(canonical.values())

    duplicate_mappings = [
        name for name, count in mapping_counts.items()
        if count > 1
    ]

    for exp in EXPECTED_SHEETS:
        if mapping_counts[exp] == 0:
            missing_sheets.append(exp)

    print("\nWORKSHEET COVERAGE CHECK")
    print("Expected worksheets:", len(EXPECTED_SHEETS))
    print("Actual worksheets:", len(sheets))
    print("Missing worksheets:", missing_sheets or "None")
    print("Unexpected worksheets:", unexpected_sheets or "None")
    print("Duplicate worksheet mappings:", duplicate_mappings or "None")

    if missing_sheets or unexpected_sheets or duplicate_mappings:
        coverage_status = "REVIEW"
    else:
        coverage_status = "PASS"

    print("Coverage Status:", coverage_status)

    report = []

    total_nulls = 0
    total_blanks = 0
    cols_with_missing = 0
    cols_clean = 0

    clean_checks = set()
    issue_checks = set()
    not_testable_checks = set()

    renamed_cols = {}

    print("\nMISSING-VALUE CHECK")
    print("-" * 110)

    for name, df in sheets.items():

        exp = canonical.get(name)

        if exp is None:
            print(name, "| NOT AN EXPECTED WORKSHEET - review required")
            issue_checks.add(("unexpected_sheet", name))
            continue

        cols, dups = clean_column_names(df)

        if dups:
            renamed_cols[name] = dups
            issue_checks.add(("duplicate_columns", name))

        df.columns = cols

        keys = SHEET_KEYS.get(exp, [])

        for pos, col in enumerate(cols):

            series = df.iloc[:, pos]

            nulls = int(series.isna().sum())
            blanks = count_blanks(series)

            check_id = (name, col)

            if nulls == 0 and blanks == 0:
                cols_clean += 1
                clean_checks.add(check_id)
                continue

            cols_with_missing += 1
            total_nulls += nulls
            total_blanks += blanks

            status = classify(exp, col, nulls, blanks)

            if status == "expected by design":
                clean_checks.add(check_id)
            else:
                issue_checks.add(check_id)

            pct = (
                0.0 if len(df) == 0
                else 100 * nulls / len(df)
            )

            print(
                name, "|", col,
                "| Rows:", len(df),
                "| Nulls:", nulls,
                "| Blanks:", blanks,
                "| Null %:", round(pct, 1),
                "| Status:", status
            )

            report.append({
                "sheet": name,
                "column": col,
                "rows": len(df),
                "nulls": nulls,
                "null_pct": round(pct, 1),
                "blank_strings": blanks,
                "status": status
            })

    print("\nSUMMARY")
    print("-" * 60)

    print("Sheets checked:", len(sheets))
    print("Columns with missing values:", cols_with_missing)
    print("Completely filled columns:", cols_clean)
    print("Total null cells:", total_nulls)
    print("Total blank strings:", total_blanks)

    if renamed_cols:
        print("Duplicate column labels renamed:", renamed_cols)
    else:
        print("Duplicate column labels: None")

    print("\nEXPECTED NULL VALIDATION")
    print("-" * 60)

    for (sheet, col), expected in EXPECTED_NULLS.items():

        actual_sheets = [
            name for name, exp in canonical.items()
            if exp == sheet
        ]

        check_id = ("expected_null", sheet, col)

        if len(actual_sheets) != 1:
            print(
                sheet, "/", col,
                "- NOT TESTABLE | worksheet missing or ambiguous"
            )
            not_testable_checks.add(check_id)
            continue

        actual_sheet = actual_sheets[0]
        df = sheets[actual_sheet]

        cols, _ = clean_column_names(df)

        positions = [
            i for i, name in enumerate(cols)
            if name == col
        ]

        if len(positions) != 1:
            print(
                sheet, "/", col,
                "- NOT TESTABLE | column missing or ambiguous"
            )
            not_testable_checks.add(check_id)
            continue

        series = df.iloc[:, positions[0]]

        nulls = int(series.isna().sum())
        blanks = count_blanks(series)

        if nulls == expected and blanks == 0:

            print(
                sheet, "/", col,
                "- PASS | Expected:", expected,
                "| Actual:", nulls,
                "| Blanks:", blanks
            )

            clean_checks.add(check_id)

        else:

            print(
                sheet, "/", col,
                "- REVIEW | Expected:", expected,
                "| Actual:", nulls,
                "| Blanks:", blanks
            )

            issue_checks.add(check_id)

    print("\nFINAL VALIDATION SUMMARY")
    print("-" * 60)

    print("Checks clean:", len(clean_checks))
    print("Checks with an issue:", len(issue_checks))
    print("Checks not testable:", len(not_testable_checks))

    if (
        missing_sheets
        or unexpected_sheets
        or duplicate_mappings
        or issue_checks
        or not_testable_checks
    ):
        print("Final Status: REVIEW REQUIRED")
    else:
        print("Final Status: PASS")
        print("All detected missing values match the expected plan.")

    if csv_path:

        columns = [
            "sheet", "column", "rows", "nulls",
            "null_pct", "blank_strings", "status"
        ]

        pd.DataFrame(
            report, columns=columns
        ).to_csv(csv_path, index=False)

        print("\nReport saved to:", csv_path)


if __name__ == "__main__":

    arg_path = sys.argv[1] if len(sys.argv) > 1 else PATH
    arg_csv = sys.argv[2] if len(sys.argv) > 2 else None

    main(arg_path, arg_csv)

