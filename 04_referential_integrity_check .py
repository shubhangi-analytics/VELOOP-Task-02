"""
VELOOP Task 02 - Step 4: Orphan / Referential Integrity Check

Every user_id in sessions, events, daily, tasks, milestones and
the audit sheet must exist in 01_Users_1000.

Every session_id in events, tasks, milestones and the audit sheet
must exist in 02_Sessions.

Null values are skipped because they are checked separately by
03_missing_values_check.py.

The 40 blank session_id values in 06_Milestones are missing values,
not orphan IDs.

The audit sheet is informational and does not fail the overall result.

Feature-name consistency is checked in both directions.

Usage:
python 04_referential_integrity_check.py [workbook.xlsx] [report.csv]
"""

import sys
import pandas as pd
from numbers import Number, Integral
import math

PATH = "VELOOP_Simulated_User_Behavior_1000.xlsx"


CHECKS = [

    # child sheet, child column, parent sheet, parent column,
    # expected orphans, informational, note

    ("02_Sessions", "user_id", "01_Users_1000", "user_id", 0, False, ""),
    ("03_Feature_Events", "user_id", "01_Users_1000", "user_id", 0, False, ""),
    ("03_Feature_Events", "session_id", "02_Sessions", "session_id", 0, False, ""),
    ("04_Daily_Activity", "user_id", "01_Users_1000", "user_id", 0, False, ""),
    ("05_Task_Activity", "user_id", "01_Users_1000", "user_id", 0, False, ""),
    ("05_Task_Activity", "session_id", "02_Sessions", "session_id", 0, False, ""),
    ("06_Milestones", "user_id", "01_Users_1000", "user_id", 0, False, ""),

    (
        "06_Milestones",
        "session_id",
        "02_Sessions",
        "session_id",
        0,
        False,
        "40 blank session IDs; checked separately as missing values"
    ),

    (
        "10_Event_Data_Quality_Audit",
        "user_id",
        "01_Users_1000",
        "user_id",
        0,
        True,
        "audit sheet, informational"
    ),

    (
        "10_Event_Data_Quality_Audit",
        "session_id",
        "02_Sessions",
        "session_id",
        0,
        True,
        "audit sheet, informational"
    ),
]


KNOWN_SHEETS = [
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


def canonical_sheet(name):

    norm = str(name).strip().lower()

    for known in KNOWN_SHEETS:

        if known.lower() == norm:
            return known

    for known in KNOWN_SHEETS:

        prefix = known.lower().split("_")[0] + "_"

        if norm.startswith(prefix):
            return known

    return str(name).strip()


def normalize_id(value):

    if isinstance(value, bool):
        return str(value)

    if isinstance(value, Integral):
        return str(int(value))

    if isinstance(value, Number):

        try:

            numeric = float(value)

            if math.isfinite(numeric) and numeric.is_integer():
                return str(int(numeric))

        except (ValueError, OverflowError):

            pass

    return str(value).strip()


def id_set(df, column):

    return set(
        df[column].dropna().map(normalize_id)
    )


def main(path=PATH, csv_path=None):

    raw = pd.read_excel(path, sheet_name=None)

    sheets = {}

    for name, df in raw.items():

        df.columns = [str(c).strip() for c in df.columns]

        canonical = canonical_sheet(name)

        if canonical in sheets:

            sys.exit(
                "ERROR: Duplicate worksheet mapping: " + canonical
            )

        sheets[canonical] = df

    print("Workbook: " + str(path))
    print("Worksheets found: " + str(len(sheets)))
    print("")

    problems = []
    report = []

    checks_clean = 0
    checks_with_issue = 0
    checks_not_testable = 0
    informational_findings = 0

    # Required parent worksheets and columns.

    parent_requirements = {

        "01_Users_1000": "user_id",
        "02_Sessions": "session_id"

    }

    for parent, key in parent_requirements.items():

        if parent not in sheets:

            sys.exit(
                "ERROR: Parent worksheet missing: " + parent
            )

        if key not in sheets[parent].columns:

            sys.exit(
                "ERROR: Required parent column missing: "
                + parent + " / " + key
            )

    # Create valid ID sets from the correct parent worksheets.

    valid_ids = {}

    for parent, key in parent_requirements.items():

        valid_ids[parent] = id_set(sheets[parent], key)

        print(
            "Valid " + key + " values: "
            + str(len(valid_ids[parent]))
        )

    print("")

    header = (

        "{:<30s} {:<14s} {:<18s} {:>7s} {:>9s} "
        "{:>7s} {:>7s}  {:<25s} {}".format(

            "Child sheet",
            "Column",
            "Parent",
            "Rows",
            "Non-null",
            "Orphan",
            "Distinct",
            "Status",
            "Note"

        )

    )

    print(header)
    print("-" * len(header))

    # Referential-integrity checks.

    for child, child_col, parent, parent_col, expected, informational, note in CHECKS:

        row = {

            "child_sheet": child,
            "child_column": child_col,
            "parent_sheet": parent,
            "parent_column": parent_col,
            "rows": None,
            "non_null_values": None,
            "orphan_rows": None,
            "distinct_orphan_values": None,
            "expected": expected,
            "status": "",
            "note": note

        }

        # Missing child worksheet.

        if child not in sheets:

            row["status"] = "NOT TESTABLE - SHEET NOT FOUND"

            print(child + " - " + row["status"])

            report.append(row)

            checks_not_testable += 1

            if not informational:

                problems.append(
                    "Required worksheet missing: " + child
                )

            continue

        # Missing child column.

        if child_col not in sheets[child].columns:

            row["status"] = "NOT TESTABLE - COLUMN NOT FOUND"

            print(
                child + " / " + child_col
                + " - " + row["status"]
            )

            report.append(row)

            checks_not_testable += 1

            if not informational:

                problems.append(
                    "Required column missing: "
                    + child + " / " + child_col
                )

            continue

        child_df = sheets[child]

        values = (
            child_df[child_col]
            .dropna()
            .map(normalize_id)
        )

        # Use the parent specified in CHECKS.

        valid = valid_ids[parent]

        orphan_mask = ~values.isin(valid)

        orphan_values = values[orphan_mask]

        orphan_rows = int(orphan_mask.sum())

        distinct_orphans = int(orphan_values.nunique())

        if orphan_rows == expected:

            status = "PASS"

            checks_clean += 1

        elif informational:

            status = "INFO - differs from expected"

            informational_findings += 1

        else:

            status = "FAIL"

            checks_with_issue += 1

            problems.append(

                child + " / " + child_col
                + ": unexpected orphan values found"

            )

        print(

            "{:<30s} {:<14s} {:<18s} {:>7,d} {:>9,d} "
            "{:>7,d} {:>7,d}  {:<25s} {}".format(

                child,
                child_col,
                parent,
                len(child_df),
                len(values),
                orphan_rows,
                distinct_orphans,
                status,
                note

            )

        )

        row["rows"] = len(child_df)

        row["non_null_values"] = len(values)

        row["orphan_rows"] = orphan_rows

        row["distinct_orphan_values"] = distinct_orphans

        row["status"] = status

        report.append(row)

        if orphan_rows:

            print("  Sample orphan values:")

            for value in orphan_values.unique()[:10]:

                print("   ", value)

            print("  Original rows are preserved for investigation.")

    # Feature-name consistency check.

    print("")

    feature_sheets_available = (
        "07_Feature_Usage" in sheets
        and "03_Feature_Events" in sheets
    )

    feature_columns_available = (

        feature_sheets_available

        and "feature_name" in sheets["07_Feature_Usage"].columns

        and "feature_name" in sheets["03_Feature_Events"].columns

    )

    if not feature_sheets_available or not feature_columns_available:

        if not feature_sheets_available:

            reason = "Required feature worksheet not found"

        else:

            reason = "Required feature_name column not found"

        print("Feature-name comparison: NOT TESTABLE")
        print(reason)

        checks_not_testable += 1

        problems.append(
            "Feature-name consistency check could not be performed: "
            + reason
        )

        report.append({

            "child_sheet": "07_Feature_Usage",
            "child_column": "feature_name",
            "parent_sheet": "03_Feature_Events",
            "parent_column": "feature_name",
            "rows": None,
            "non_null_values": None,
            "orphan_rows": None,
            "distinct_orphan_values": None,
            "expected": 0,
            "status": "NOT TESTABLE",
            "note": reason

        })

    else:

        summary = (

            sheets["07_Feature_Usage"]["feature_name"]
            .dropna()
            .astype(str)
            .str.strip()
            .str.lower()

        )

        events = (

            sheets["03_Feature_Events"]["feature_name"]
            .dropna()
            .astype(str)
            .str.strip()
            .str.lower()

        )

        summary_features = set(summary.unique())

        event_features = set(events.unique())

        unknown = sorted(
            summary_features - event_features,
            key=str
        )

        missing_from_summary = sorted(
            event_features - summary_features,
            key=str
        )

        print(
            "Feature Usage names not found in Feature Events: "
            + str(len(unknown))
        )

        for value in unknown[:20]:

            print(" ", value)

        print(
            "Feature Events names not found in Feature Usage: "
            + str(len(missing_from_summary))
        )

        for value in missing_from_summary[:20]:

            print(" ", value)

        feature_status = (
            "PASS"
            if not unknown and not missing_from_summary
            else "FAIL"
        )

        report.append({

            "child_sheet": "07_Feature_Usage",
            "child_column": "feature_name",
            "parent_sheet": "03_Feature_Events",
            "parent_column": "feature_name",
            "rows": len(sheets["07_Feature_Usage"]),
            "non_null_values": len(summary),
            "orphan_rows": len(unknown),
            "distinct_orphan_values": len(unknown),
            "expected": 0,
            "status": feature_status,
            "note": (
                "Bidirectional feature-name consistency check; "
                "case and surrounding spaces ignored"
            )

        })

        if feature_status == "FAIL":

            checks_with_issue += 1

            problems.append(
                "Feature-name consistency check failed"
            )

        else:

            checks_clean += 1

    # Worksheet coverage.

    missing_sheets = [

        sheet for sheet in KNOWN_SHEETS
        if sheet not in sheets

    ]

    unexpected_sheets = [

        sheet for sheet in sheets
        if sheet not in KNOWN_SHEETS

    ]

    print("")
    print("=" * 80)
    print("WORKSHEET COVERAGE")
    print("=" * 80)

    print("Expected worksheets:", len(KNOWN_SHEETS))

    print("Actual worksheets:", len(sheets))

    print(
        "Missing worksheets:",
        ", ".join(missing_sheets) if missing_sheets else "None"
    )

    print(
        "Unexpected worksheets:",
        ", ".join(unexpected_sheets) if unexpected_sheets else "None"
    )

    coverage_status = (
        "PASS" if not missing_sheets else "FAIL"
    )

    print("Coverage Status:", coverage_status)

    if missing_sheets:

        problems.append(
            "Required plan worksheets are missing"
        )

    # Save CSV report.

    if csv_path:

        pd.DataFrame(report).to_csv(
            csv_path,
            index=False
        )

        print("")
        print("Report saved to:", csv_path)

    # Final validation summary.

    print("")
    print("=" * 80)
    print("FINAL VALIDATION SUMMARY")
    print("=" * 80)

    print("Checks clean:", checks_clean)

    print("Checks with issue:", checks_with_issue)

    print("Checks not testable:", checks_not_testable)

    print("Informational findings:", informational_findings)

    if problems:

        print("OVERALL STATUS: FAIL")

        print("Issues requiring investigation:")

        for problem in problems:

            print("-", problem)

    else:

        print("OVERALL STATUS: PASS")

        print("All required validation checks passed.")

        print("No unexpected orphan values were found.")

    print("")

    print(
        "Worksheets checked:",
        len(sheets),
        "of",
        len(KNOWN_SHEETS)
    )


if __name__ == "__main__":

    arg_path = (
        sys.argv[1]
        if len(sys.argv) > 1
        else PATH
    )

    arg_csv = (
        sys.argv[2]
        if len(sys.argv) > 2
        else None
    )

    main(arg_path, arg_csv)