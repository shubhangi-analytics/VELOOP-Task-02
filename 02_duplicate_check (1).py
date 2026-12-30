
"""
VELOOP TASK 02 - STEP 2: DUPLICATE RECORD CHECK

Purpose:
1. Identify duplicate natural keys in all worksheets.
2. Identify exact duplicate rows.
3. Check duplicate column names.
4. Check natural keys after trimming and lower-casing.
5. Verify intentional duplicates in the audit sheet.
6. Verify expected and unexpected worksheet coverage.
7. Preserve the original workbook without modification.
"""

import sys
import pandas as pd


# --------------------------------------------------
# 1. WORKBOOK PATH
# --------------------------------------------------

PATH = r"C:\Users\Lenovo\Downloads\VELOOP_Simulated_User_Behavior_1000.xlsx"


# --------------------------------------------------
# 2. NATURAL KEYS FOR ALL WORKSHEETS
# --------------------------------------------------

SHEET_KEYS = {

    "01_Users_1000": ["user_id"],
    "02_Sessions": ["session_id"],
    "03_Feature_Events": ["event_id"],
    "04_Daily_Activity": ["user_id", "activity_date"],
    "05_Task_Activity": ["activity_id"],
    "06_Milestones": ["user_id", "milestone_type"],
    "07_Feature_Usage": ["feature_name"],
    "08_Data_Dictionary": ["dataset", "field_name"],
    "09_README_Status": ["Item"],
    "10_Event_Data_Quality_Audit": ["event_id"]

}


EXPECTED_SHEETS = set(SHEET_KEYS.keys())


# --------------------------------------------------
# 3. EXPECTED AUDIT DUPLICATE EVENT IDS
# --------------------------------------------------

EXPECTED_AUDIT_IDS = {

    "EVT00006040",
    "EVT00006379",
    "EVT00011275",
    "EVT00014772",
    "EVT00017051",
    "EVT00021600",
    "EVT00025552",
    "EVT00028196",
    "EVT00030205",
    "EVT00034075"

}


# --------------------------------------------------
# 4. VALUE NORMALIZATION FUNCTION
# --------------------------------------------------

def normalize_value(value):

    if isinstance(value, str):
        return value.strip().lower()

    return value


# --------------------------------------------------
# 5. DUPLICATE CHECK FUNCTION
# --------------------------------------------------

def check_duplicates(sheet_name, original_df):

    df = original_df.copy()

    # Remove unnecessary spaces from column names
    df.columns = [
        str(col).strip() for col in df.columns
    ]

    # Check duplicate column names after normalization
    normalized_columns = [
        col.strip().lower() for col in df.columns
    ]

    duplicate_columns = pd.Index(
        normalized_columns
    ).duplicated(keep=False)

    duplicate_column_names = [
        df.columns[i]
        for i, duplicate in enumerate(duplicate_columns)
        if duplicate
    ]

    # Get natural keys for the worksheet
    keys = SHEET_KEYS[sheet_name]

    # Verify that all required key columns exist
    missing_columns = [
        col for col in keys
        if col not in df.columns
    ]

    if missing_columns:

        return {
            "sheet": sheet_name,
            "rows": len(df),
            "key": " + ".join(keys),
            "duplicate_key_rows": "NOT CHECKED",
            "extra_key_rows": "NOT CHECKED",
            "exact_duplicate_rows": int(
                df.duplicated(keep=False).sum()
            ),
            "extra_exact_rows": int(
                df.duplicated(keep="first").sum()
            ),
            "duplicate_columns": ", ".join(
                duplicate_column_names
            ),
            "status": "ERROR - Key columns missing"
        }

    # --------------------------------------------------
    # 6. NATURAL KEY DUPLICATE CHECK
    # --------------------------------------------------

    key_df = df[keys].copy()

    # Exclude records with incomplete natural keys
    valid_mask = key_df.notna().all(axis=1)

    # Normalize text values
    normalized_key_df = key_df.loc[
        valid_mask
    ].apply(
        lambda col: col.map(normalize_value)
    )

    # Identify duplicate natural keys
    duplicate_key_mask = normalized_key_df.duplicated(
        keep=False
    )

    extra_key_mask = normalized_key_df.duplicated(
        keep="first"
    )

    duplicate_key_rows = int(
        duplicate_key_mask.sum()
    )

    extra_key_rows = int(
        extra_key_mask.sum()
    )

    # --------------------------------------------------
    # 7. EXACT DUPLICATE ROW CHECK
    # --------------------------------------------------

    exact_duplicate_rows = int(
        df.duplicated(keep=False).sum()
    )

    extra_exact_rows = int(
        df.duplicated(keep="first").sum()
    )

    # --------------------------------------------------
    # 8. AUDIT SHEET VALIDATION
    # --------------------------------------------------

    audit_check = "NOT APPLICABLE"

    if sheet_name == "10_Event_Data_Quality_Audit":

        # Identify duplicated event IDs
        duplicated_ids = set(
            normalized_key_df.loc[
                duplicate_key_mask,
                "event_id"
            ]
        )

        expected_normalized_ids = {
            event_id.lower()
            for event_id in EXPECTED_AUDIT_IDS
        }

        # Verify expected duplicate IDs
        audit_ids_match = (
            duplicated_ids == expected_normalized_ids
        )

        # Verify that every expected ID appears exactly twice
        event_id_counts = normalized_key_df[
            "event_id"
        ].value_counts()

        each_id_appears_twice = all(
            event_id_counts.get(event_id, 0) == 2
            for event_id in expected_normalized_ids
        )

        # Verify that both rows of each duplicate pair are identical
        duplicate_pairs_identical = True

        for event_id in expected_normalized_ids:

            matching_rows = df[
                df["event_id"].map(normalize_value)
                == event_id
            ]

            if len(matching_rows) != 2:

                duplicate_pairs_identical = False
                break

            if not matching_rows.iloc[0].equals(
                matching_rows.iloc[1]
            ):

                duplicate_pairs_identical = False
                break

        # Verify overall duplicate counts
        audit_counts_match = (
            duplicate_key_rows == 20
            and extra_key_rows == 10
            and exact_duplicate_rows == 20
            and extra_exact_rows == 10
        )

        audit_check = (
            "PASS"
            if (
                audit_ids_match
                and each_id_appears_twice
                and duplicate_pairs_identical
                and audit_counts_match
            )
            else "REVIEW REQUIRED"
        )

    # --------------------------------------------------
    # 9. FINAL STATUS CLASSIFICATION
    # --------------------------------------------------

    if duplicate_column_names:

        status = "REVIEW REQUIRED - Duplicate column names"

    elif sheet_name == "10_Event_Data_Quality_Audit":

        if audit_check == "PASS":

            status = (
                "EXPECTED BY DESIGN - "
                "Audit duplicates verified"
            )

        else:

            status = (
                "REVIEW REQUIRED - "
                "Audit duplicates differ"
            )

    elif duplicate_key_rows > 0 or exact_duplicate_rows > 0:

        status = "REVIEW REQUIRED - Duplicates detected"

    else:

        status = "PASS - No duplicates detected"

    return {

        "sheet": sheet_name,
        "rows": len(df),
        "key": " + ".join(keys),
        "duplicate_key_rows": duplicate_key_rows,
        "extra_key_rows": extra_key_rows,
        "exact_duplicate_rows": exact_duplicate_rows,
        "extra_exact_rows": extra_exact_rows,

        "duplicate_columns": (
            ", ".join(duplicate_column_names)
            if duplicate_column_names
            else "None"
        ),

        "audit_check": audit_check,
        "status": status

    }


# --------------------------------------------------
# 10. MAIN PROGRAM
# --------------------------------------------------

def main(path=PATH):

    # Read all worksheets
    sheets = pd.read_excel(
        path,
        sheet_name=None
    )

    print("=" * 110)
    print("VELOOP TASK 02 - STEP 2: DUPLICATE RECORD CHECK")
    print("=" * 110)

    print(f"\nWorkbook: {path}")
    print(f"Total worksheets found: {len(sheets)}")

    actual_sheets = set(sheets.keys())

    # --------------------------------------------------
    # 11. WORKSHEET COVERAGE CHECK
    # --------------------------------------------------

    missing_sheets = sorted(
        EXPECTED_SHEETS - actual_sheets
    )

    unexpected_sheets = sorted(
        actual_sheets - EXPECTED_SHEETS
    )

    print("\nWORKSHEET COVERAGE CHECK")
    print("-" * 110)

    print(
        f"Expected worksheets: {len(EXPECTED_SHEETS)}"
    )

    print(
        f"Actual worksheets: {len(actual_sheets)}"
    )

    print(
        "Missing worksheets:",
        missing_sheets or "None"
    )

    print(
        "Unexpected worksheets:",
        unexpected_sheets or "None"
    )

    if not missing_sheets and not unexpected_sheets:

        print("Coverage Status: PASS")

    else:

        print("Coverage Status: REVIEW REQUIRED")

    # --------------------------------------------------
    # 12. PROCESS ALL EXPECTED WORKSHEETS
    # --------------------------------------------------

    results = []

    for sheet_name in SHEET_KEYS:

        if sheet_name in sheets:

            result = check_duplicates(
                sheet_name,
                sheets[sheet_name]
            )

            results.append(result)

    results_df = pd.DataFrame(results)

    print("\nDUPLICATE CHECK SUMMARY")
    print("-" * 110)

    print(
        results_df.to_string(index=False)
    )

    # --------------------------------------------------
    # 13. DISPLAY AUDIT DUPLICATE EVENT IDS
    # --------------------------------------------------

    audit_df = sheets.get(
        "10_Event_Data_Quality_Audit"
    )

    if audit_df is not None:

        audit_df = audit_df.copy()

        audit_df.columns = [
            str(col).strip()
            for col in audit_df.columns
        ]

        duplicate_audit_rows = audit_df[
            audit_df.duplicated(
                subset=["event_id"],
                keep=False
            )
        ]

        duplicate_audit_ids = sorted(
            duplicate_audit_rows["event_id"]
            .dropna()
            .map(normalize_value)
            .unique()
        )

        print("\nEXPECTED AUDIT DUPLICATE EVENT IDS")
        print("-" * 110)

        for event_id in duplicate_audit_ids:

            print(event_id)

        print(
            f"\nTotal distinct duplicated event IDs: "
            f"{len(duplicate_audit_ids)}"
        )

    # --------------------------------------------------
    # 14. FINAL VALIDATION SUMMARY
    # --------------------------------------------------

    print("\n" + "=" * 110)
    print("FINAL VALIDATION SUMMARY")
    print("=" * 110)

    print(
        f"Expected worksheets: {len(EXPECTED_SHEETS)}"
    )

    print(
        f"Worksheets found: {len(actual_sheets)}"
    )

    print(
        f"Worksheets checked: {len(results_df)}"
    )

    print(
        "Missing worksheets:",
        missing_sheets or "None"
    )

    print(
        "Unexpected worksheets:",
        unexpected_sheets or "None"
    )

    print("\nOriginal workbook has not been modified.")

    print("=" * 110)


# --------------------------------------------------
# 15. EXECUTION
# --------------------------------------------------

if __name__ == "__main__":

    main(
        sys.argv[1]
        if len(sys.argv) > 1
        else PATH
    )



   

 
 