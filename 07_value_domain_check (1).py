"""
VELOOP TASK 02 - STEP 12: VALUE-DOMAIN CHECK

Purpose:
1. Check whether all expected worksheets are present.
2. Check whether required columns exist in their correct worksheets.
3. Inspect categorical columns and their distinct values.
4. Validate expected distinct counts and value domains.
5. Compare expected and actual frequencies for selected columns.
6. Identify single-value and high-cardinality columns.
7. Detect duplicate column headers and HTML-escaped values.
8. Compare feature names and milestone source events across worksheets.
9. Treat the audit worksheet as AUDIT ONLY.
10. Export detailed results into CSV reports.

The original Excel workbook is read-only and is never modified.
"""

from pathlib import Path
from collections import Counter
from html import unescape
import pandas as pd
from openpyxl import load_workbook


# ============================================================
# 1. FILE CONFIGURATION
# ============================================================

FILE_PATH = (
    Path.home()
    / "Downloads"
    / "VELOOP_Simulated_User_Behavior_1000.xlsx"
)

REPORT_PATH = Path.home() / "Downloads"

VALUE_REPORT = REPORT_PATH / "step12_value_domain_report.csv"
COVERAGE_REPORT = REPORT_PATH / "step12_coverage_report.csv"


# ============================================================
# 2. EXPECTED WORKSHEETS
# ============================================================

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


AUDIT_SHEET = "10_Event_Data_Quality_Audit"

REFERENCE_SHEETS = {
    "08_Data_Dictionary",
    "09_README_Status",
}


# ============================================================
# 3. EXPECTED WORKSHEET-COLUMN PAIRS
# ============================================================

EXPECTED_COLUMNS = {
    ("01_Users_1000", "acquisition_source"),
    ("01_Users_1000", "primary_device"),

    ("02_Sessions", "session_status"),
    ("02_Sessions", "device"),

    ("03_Feature_Events", "feature_name"),
    ("03_Feature_Events", "event_name"),
    ("03_Feature_Events", "event_status"),
    ("03_Feature_Events", "platform"),
    ("03_Feature_Events", "device"),

    ("04_Daily_Activity", "active_flag"),

    ("05_Task_Activity", "task_category"),
    ("05_Task_Activity", "failure_reason"),
    ("05_Task_Activity", "task_status"),
    ("05_Task_Activity", "device"),

    ("06_Milestones", "milestone_type"),
    ("06_Milestones", "source_event"),

    ("07_Feature_Usage", "feature_name"),
}


# ============================================================
# 4. EXPECTED DISTINCT COUNTS
# ============================================================

EXPECTED_DISTINCT_COUNTS = {
    ("03_Feature_Events", "feature_name"): 15,
    ("07_Feature_Usage", "feature_name"): 15,

    ("01_Users_1000", "acquisition_source"): 7,

    ("05_Task_Activity", "task_category"): 8,
    ("05_Task_Activity", "failure_reason"): 5,

    ("06_Milestones", "milestone_type"): 12,
}


# ============================================================
# 5. EXPECTED VALUE DOMAINS
# ============================================================

EXPECTED_VALUES = {
    ("03_Feature_Events", "event_status"): {
        "Started",
        "Success",
        "Abandoned",
        "Failed",
    },

    ("05_Task_Activity", "task_status"): {
        "Completed",
        "Abandoned",
        "Failed",
        "Pending",
    },

    ("01_Users_1000", "primary_device"): {
        "Android",
        "Windows",
        "iOS",
        "macOS",
    },

    ("02_Sessions", "device"): {
        "Android",
        "Windows",
        "iOS",
        "macOS",
    },

    ("03_Feature_Events", "device"): {
        "Android",
        "Windows",
        "iOS",
        "macOS",
    },

    ("05_Task_Activity", "device"): {
        "Android",
        "Windows",
        "iOS",
        "macOS",
    },

    ("03_Feature_Events", "platform"): {
        "Web",
    },

    ("04_Daily_Activity", "active_flag"): {
        "Yes",
    },
}


# ============================================================
# 6. EXPECTED FREQUENCIES
# ============================================================

EXPECTED_FREQUENCIES = {
    ("03_Feature_Events", "event_status"): {
        "Started": 18628,
        "Success": 14428,
        "Abandoned": 1764,
        "Failed": 884,
    },

    ("05_Task_Activity", "task_status"): {
        "Completed": 5627,
        "Abandoned": 2051,
        "Failed": 1520,
        "Pending": 648,
    },
}


# ============================================================
# 7. ADDITIONAL CONFIGURATION
# ============================================================

# These columns should display their complete distinct-value list.
FULL_LIST_COLUMNS = {
    ("03_Feature_Events", "event_name"),
}

# These columns may legitimately contain only one value.
SINGLE_VALUE_LIMITATIONS = {
    ("03_Feature_Events", "platform"),
    ("04_Daily_Activity", "active_flag"),
}

# Maximum number of distinct values for automatic categorical inspection.
MAX_CATEGORICAL = 50

# Number of values displayed for high-cardinality columns.
HIGH_CARDINALITY_SAMPLE = 10

# Identifier columns are excluded from categorical inspection.
IDENTIFIER_SUFFIXES = ("_id",)


# ============================================================
# 8. HELPER FUNCTIONS
# ============================================================

def display_value(value):
    """
    Convert a value into a clean display string.
    HTML entities are decoded for logical value comparisons.
    """

    if pd.isna(value):
        return ""

    return unescape(str(value).strip())


def raw_display_value(value):
    """
    Return the stored value after trimming whitespace.
    HTML entities are deliberately not decoded here.
    """

    if pd.isna(value):
        return ""

    return str(value).strip()


def canonical_sheet(sheet_name):
    """
    Match worksheet names against the expected worksheet list.

    Matching is case-insensitive and trimmed.
    Exact matches are prioritised.
    Prefix matches are used only when an exact match is unavailable.

    Returns (expected worksheet name, matched_by_prefix).
    """

    norm = str(sheet_name).strip().lower()

    for expected in EXPECTED_SHEETS:
        if norm == expected.lower():
            return expected, False

    matches = [
        expected
        for expected in EXPECTED_SHEETS
        if norm.startswith(expected.lower())
    ]

    if len(matches) == 1:
        return matches[0], True

    return None, False


def is_categorical(series):
    """
    Identify columns suitable for categorical inspection.

    Identifier columns are excluded.
    Text, Boolean and low-cardinality numeric columns are included.
    """

    column_name = str(series.name).strip().lower()

    if column_name.endswith(IDENTIFIER_SUFFIXES):
        return False

    if (
        pd.api.types.is_object_dtype(series)
        or pd.api.types.is_string_dtype(series)
        or pd.api.types.is_bool_dtype(series)
        or isinstance(series.dtype, pd.CategoricalDtype)
    ):
        return True

    if pd.api.types.is_numeric_dtype(series):
        distinct_count = series.nunique(dropna=True)

        return distinct_count <= MAX_CATEGORICAL

    return False


def empty_row(
    sheet,
    column,
    check,
    status,
    note="",
    expected="",
    actual="",
):
    """
    Create a standard report row.
    """

    return {
        "Worksheet": sheet,
        "Column": column,
        "Check": check,
        "Status": status,
        "Expected": expected,
        "Actual": actual,
        "Note": note,
    }


def get_clean_set(series):
    """
    Return non-empty, HTML-decoded distinct values.
    """

    return {
        display_value(value)
        for value in series.dropna()
        if display_value(value) != ""
    }


def get_raw_frequency(series):
    """
    Return frequencies after trimming whitespace.

    HTML entities remain unchanged so that the frequency check
    reflects the values actually stored in the workbook.
    """

    values = [
        raw_display_value(value)
        for value in series.dropna()
        if raw_display_value(value) != ""
    ]

    return Counter(values)


# ============================================================
# 9. INITIAL VALIDATION
# ============================================================

if not FILE_PATH.exists():
    raise FileNotFoundError(
        f"Workbook not found: {FILE_PATH}"
    )


print("=" * 80)
print("VELOOP TASK 02 - STEP 12: VALUE-DOMAIN CHECK")
print("=" * 80)

print(f"\nWorkbook: {FILE_PATH.name}")


# Read workbook in read-only mode.
excel_file = pd.ExcelFile(FILE_PATH)

actual_sheet_names = excel_file.sheet_names

print(f"Worksheets found: {len(actual_sheet_names)}")


# ============================================================
# 10. WORKSHEET MAPPING
# ============================================================

sheet_mapping = {}
duplicate_mappings = []
prefix_mappings = []

# Exact names are processed first, so a prefix-named sheet can
# never replace the real worksheet.
ordered_sheet_names = sorted(
    actual_sheet_names,
    key=lambda name: canonical_sheet(name)[1],
)

for actual_name in ordered_sheet_names:

    canonical_name, by_prefix = canonical_sheet(actual_name)

    if canonical_name is None:
        continue

    if canonical_name not in sheet_mapping:

        sheet_mapping[canonical_name] = actual_name

        if by_prefix:
            prefix_mappings.append(
                {
                    "Expected worksheet": canonical_name,
                    "Matched worksheet": actual_name,
                }
            )

    else:

        duplicate_mappings.append(
            {
                "Expected worksheet": canonical_name,
                "First worksheet": sheet_mapping[canonical_name],
                "Additional worksheet": actual_name,
            }
        )


missing_sheets = sorted(
    set(EXPECTED_SHEETS) - set(sheet_mapping)
)

unexpected_sheets = sorted(
    set(actual_sheet_names) - set(sheet_mapping.values())
)


# ============================================================
# 11. WORKSHEET COVERAGE CHECK
# ============================================================

coverage_rows = []

coverage_status = (
    "PASS"
    if not missing_sheets
    and not unexpected_sheets
    and not duplicate_mappings
    and not prefix_mappings
    else "ISSUE"
)

coverage_rows.append(
    empty_row(
        "WORKBOOK",
        "",
        "Worksheet coverage",
        coverage_status,
        note=(
            f"Missing: {missing_sheets or 'None'}; "
            f"Unexpected: {unexpected_sheets or 'None'}; "
            f"Duplicate mappings: {duplicate_mappings or 'None'}; "
            f"Prefix-only matches: {prefix_mappings or 'None'}"
        ),
        expected=len(EXPECTED_SHEETS),
        actual=len(sheet_mapping),
    )
)


print("\nWORKSHEET COVERAGE CHECK")
print("-" * 80)

print(f"Expected worksheets: {len(EXPECTED_SHEETS)}")
print(f"Actual worksheets: {len(sheet_mapping)}")

print(f"Missing worksheets: {missing_sheets or 'None'}")
print(f"Unexpected worksheets: {unexpected_sheets or 'None'}")
print(f"Duplicate worksheet mappings: {duplicate_mappings or 'None'}")
print(f"Prefix-only worksheet mappings: {prefix_mappings or 'None'}")

print(f"Coverage Status: {coverage_status}")


# ============================================================
# 12. LOAD AVAILABLE WORKSHEETS
# ============================================================

dataframes = {}

for expected_name, actual_name in sheet_mapping.items():

    try:

        df = pd.read_excel(
            FILE_PATH,
            sheet_name=actual_name,
        )

        # Standardise column names.
        df.columns = (
            df.columns.astype(str)
            .str.strip()
        )

        dataframes[expected_name] = df

    except Exception as error:

        print(
            f"Unable to read worksheet {actual_name}: {error}"
        )


# ============================================================
# 13. DUPLICATE COLUMN HEADER CHECK
# ============================================================

print("\nDUPLICATE COLUMN HEADER CHECK")
print("-" * 80)

duplicate_header_issues = []

# Use openpyxl to inspect original headers.
# Pandas may automatically rename duplicate column names.

workbook = load_workbook(
    FILE_PATH,
    read_only=True,
    data_only=True,
)

for expected_name, actual_name in sheet_mapping.items():

    if expected_name in REFERENCE_SHEETS:
        continue

    worksheet = workbook[actual_name]

    raw_headers = next(
        worksheet.iter_rows(
            min_row=1,
            max_row=1,
            values_only=True,
        ),
        (),
    )

    headers = [
        str(value).strip()
        for value in raw_headers
        if value is not None and str(value).strip() != ""
    ]

    header_counts = Counter(headers)

    duplicates = [
        name
        for name, count in header_counts.items()
        if count > 1
    ]

    if duplicates:

        duplicate_header_issues.append(
            (expected_name, duplicates)
        )

        coverage_rows.append(
            empty_row(
                expected_name,
                "",
                "Duplicate column headers",
                "ISSUE",
                note=f"Duplicate headers: {duplicates}",
            )
        )

        print(
            f"{expected_name}: ISSUE - {duplicates}"
        )

    else:

        coverage_rows.append(
            empty_row(
                expected_name,
                "",
                "Duplicate column headers",
                "PASS",
                note="No duplicate column headers found.",
            )
        )

        print(f"{expected_name}: PASS")


workbook.close()


# ============================================================
# 14. NAMED-COLUMN COVERAGE CHECK
# ============================================================

print("\nNAMED-COLUMN COVERAGE CHECK")
print("-" * 80)

missing_column_pairs = []

for sheet_name, column_name in sorted(EXPECTED_COLUMNS):

    if sheet_name not in dataframes:

        missing_column_pairs.append(
            (sheet_name, column_name)
        )

        coverage_rows.append(
            empty_row(
                sheet_name,
                column_name,
                "Named-column coverage",
                "NOT TESTABLE",
                note="Expected worksheet is missing or could not be read.",
            )
        )

        print(
            f"{sheet_name}.{column_name}: NOT TESTABLE"
        )

        continue

    df = dataframes[sheet_name]

    if column_name not in df.columns:

        missing_column_pairs.append(
            (sheet_name, column_name)
        )

        coverage_rows.append(
            empty_row(
                sheet_name,
                column_name,
                "Named-column coverage",
                "NOT TESTABLE",
                note="Required column is missing.",
            )
        )

        print(
            f"{sheet_name}.{column_name}: NOT TESTABLE"
        )

    else:

        coverage_rows.append(
            empty_row(
                sheet_name,
                column_name,
                "Named-column coverage",
                "PASS",
                note="Required column is present.",
            )
        )

        print(
            f"{sheet_name}.{column_name}: PASS"
        )


named_column_status = (
    "PASS"
    if not missing_column_pairs
    else "ISSUE"
)


# ============================================================
# 15. VALUE-DOMAIN AND CATEGORICAL CHECKS
# ============================================================

print("\nVALUE-DOMAIN CHECK")
print("-" * 80)

report_rows = []

categorical_columns_inspected = 0

for sheet_name, df in dataframes.items():

    print(f"\nWorksheet: {sheet_name}")

    # Reference worksheets are not included in domain validation.
    if sheet_name in REFERENCE_SHEETS:

        report_rows.append(
            empty_row(
                sheet_name,
                "",
                "Worksheet inspection",
                "LISTED ONLY",
                note="Reference worksheet; not included in domain validation.",
            )
        )

        print("Reference worksheet - LISTED ONLY")
        continue

    # Audit worksheet: values are listed, no domain rule is applied.
    is_audit_sheet = sheet_name == AUDIT_SHEET

    if is_audit_sheet:

        report_rows.append(
            empty_row(
                sheet_name,
                "",
                "Worksheet inspection",
                "AUDIT ONLY",
                note=(
                    "Audit worksheet: values listed for inspection; "
                    "domain validation not applied."
                ),
            )
        )

        print("AUDIT ONLY - values listed, domain validation skipped")

    for column_name in df.columns:

        series = df[column_name]

        if not is_categorical(series):
            continue

        categorical_columns_inspected += 1

        key = (sheet_name, column_name)

        null_count = int(series.isna().sum())

        trimmed_values = [
            raw_display_value(value)
            for value in series.dropna()
        ]

        blank_count = sum(
            value == ""
            for value in trimmed_values
        )

        whitespace_count = sum(
            str(value) != str(value).strip()
            for value in series.dropna()
        )

        # HTML-decoded values are used for logical distinct counts.
        distinct_values = sorted(
            {
                display_value(value)
                for value in series.dropna()
                if display_value(value) != ""
            }
        )

        distinct_count = len(distinct_values)

        # Actual stored values are used for frequency checks.
        raw_frequencies = get_raw_frequency(series)

        # ----------------------------------------------------
        # Audit worksheet: list the values, apply no rule
        # ----------------------------------------------------

        if is_audit_sheet:

            audit_values = (
                distinct_values[:HIGH_CARDINALITY_SAMPLE]
                if distinct_count > MAX_CATEGORICAL
                else distinct_values
            )

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Categorical inspection",
                    "AUDIT ONLY",
                    note=(
                        f"Distinct values ({distinct_count}): "
                        f"{audit_values}"
                    ),
                    actual=distinct_count,
                )
            )

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Null and blank value inventory",
                    "AUDIT ONLY",
                    note="Null and blank values counted for review.",
                    actual=(
                        f"Nulls: {null_count}; "
                        f"Blanks: {blank_count}"
                    ),
                )
            )

            continue

        # ----------------------------------------------------
        # Categorical inspection row
        # ----------------------------------------------------

        is_high_cardinality = (
            distinct_count > MAX_CATEGORICAL
            and key not in FULL_LIST_COLUMNS
        )

        if distinct_count == 0:

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Categorical inspection",
                    "NOT TESTABLE",
                    note=(
                        "No non-empty values available for "
                        "categorical inspection."
                    ),
                    actual=0,
                )
            )

        elif is_high_cardinality:

            sample_values = distinct_values[
                :HIGH_CARDINALITY_SAMPLE
            ]

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Categorical inspection",
                    "HIGH CARDINALITY",
                    note=(
                        f"First {len(sample_values)} of "
                        f"{distinct_count} values: {sample_values}"
                    ),
                    expected=f"At most {MAX_CATEGORICAL} distinct values",
                    actual=distinct_count,
                )
            )

        elif distinct_count == 1:

            single_value_note = (
                "Expected single-value limitation."
                if key in SINGLE_VALUE_LIMITATIONS
                else "Only one distinct value found."
            )

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Categorical inspection",
                    "SINGLE VALUE",
                    note=single_value_note,
                    expected="More than one value, unless documented",
                    actual=distinct_values,
                )
            )

        else:

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Categorical inspection",
                    "PASS",
                    note=f"Distinct values: {distinct_values}",
                    expected="Categorical values inspected",
                    actual=distinct_count,
                )
            )

        # ----------------------------------------------------
        # Missing and blank values
        # ----------------------------------------------------

        report_rows.append(
            empty_row(
                sheet_name,
                column_name,
                "Null and blank value inventory",
                "PASS",
                note="Null and blank values counted for review.",
                expected="Recorded",
                actual=(
                    f"Nulls: {null_count}; "
                    f"Blanks: {blank_count}"
                ),
            )
        )

        # ----------------------------------------------------
        # Whitespace check
        # ----------------------------------------------------

        whitespace_status = (
            "ISSUE"
            if whitespace_count > 0
            else "PASS"
        )

        report_rows.append(
            empty_row(
                sheet_name,
                column_name,
                "Leading/trailing whitespace",
                whitespace_status,
                note="Whitespace is detected but the workbook is not modified.",
                expected=0,
                actual=whitespace_count,
            )
        )

        # ----------------------------------------------------
        # Expected distinct count
        # ----------------------------------------------------

        if key in EXPECTED_DISTINCT_COUNTS:

            expected_count = EXPECTED_DISTINCT_COUNTS[key]

            distinct_status = (
                "PASS"
                if distinct_count == expected_count
                else "ISSUE"
            )

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Expected distinct count",
                    distinct_status,
                    note="Distinct count uses trimmed, HTML-decoded values.",
                    expected=expected_count,
                    actual=distinct_count,
                )
            )

        # ----------------------------------------------------
        # Expected value domain
        # ----------------------------------------------------

        if key in EXPECTED_VALUES:

            expected_values = EXPECTED_VALUES[key]

            actual_values = set(distinct_values)

            unexpected_values = (
                actual_values - expected_values
            )

            if not actual_values:

                domain_status = "NOT TESTABLE"

                domain_note = (
                    "No non-empty values available for domain validation."
                )

            elif unexpected_values:

                domain_status = "ISSUE"

                domain_note = (
                    f"Unexpected values: {sorted(unexpected_values)}"
                )

            else:

                domain_status = "PASS"

                domain_note = (
                    "All observed values belong to the expected domain."
                )

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Expected value domain",
                    domain_status,
                    note=domain_note,
                    expected=sorted(expected_values),
                    actual=sorted(actual_values),
                )
            )

        # ----------------------------------------------------
        # Expected frequencies
        # ----------------------------------------------------

        if key in EXPECTED_FREQUENCIES:

            expected_frequencies = EXPECTED_FREQUENCIES[key]

            actual_frequencies = dict(raw_frequencies)

            frequency_mismatches = {}

            for value, expected_frequency in expected_frequencies.items():

                actual_frequency = actual_frequencies.get(value, 0)

                if actual_frequency != expected_frequency:

                    frequency_mismatches[value] = {
                        "Expected": expected_frequency,
                        "Actual": actual_frequency,
                    }

            unexpected_frequency_categories = (
                set(actual_frequencies)
                - set(expected_frequencies)
            )

            frequency_status = (
                "PASS"
                if not frequency_mismatches
                and not unexpected_frequency_categories
                else "ISSUE"
            )

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Expected frequencies",
                    frequency_status,
                    note=(
                        f"Frequency mismatches: {frequency_mismatches}; "
                        f"Unexpected categories: "
                        f"{sorted(unexpected_frequency_categories)}"
                    ),
                    expected=expected_frequencies,
                    actual=actual_frequencies,
                )
            )

        # ----------------------------------------------------
        # Full distinct-value listing
        # ----------------------------------------------------

        if key in FULL_LIST_COLUMNS:

            report_rows.append(
                empty_row(
                    sheet_name,
                    column_name,
                    "Full distinct-value listing",
                    "PASS",
                    note=f"Complete distinct-value list: {distinct_values}",
                    expected="Complete list",
                    actual=distinct_count,
                )
            )


# ============================================================
# 16. HTML-ESCAPED VALUE CHECK
# ============================================================

print("\nHTML-ESCAPED VALUE CHECK")
print("-" * 80)

html_escaped_values = []

for sheet_name, df in dataframes.items():

    if sheet_name in REFERENCE_SHEETS or sheet_name == AUDIT_SHEET:
        continue

    for column_name in df.columns:

        if not (
            pd.api.types.is_object_dtype(df[column_name])
            or pd.api.types.is_string_dtype(df[column_name])
        ):
            continue

        stored_values = sorted({
            str(value)
            for value in df[column_name].dropna()
        })

        for raw_value in stored_values:

            decoded_value = unescape(raw_value)

            if decoded_value != raw_value:

                html_escaped_values.append(
                    {
                        "Worksheet": sheet_name,
                        "Column": column_name,
                        "Stored value": raw_value,
                        "Decoded value": decoded_value,
                    }
                )


if html_escaped_values:

    html_status = "DOCUMENTED"

    html_note = (
        f"{len(html_escaped_values)} HTML-escaped distinct value(s) "
        "detected (distinct stored values, not rows): "
        + "; ".join(
            f"{item['Worksheet']}.{item['Column']}: "
            f"{item['Stored value']} -> {item['Decoded value']}"
            for item in html_escaped_values
        )
        + ". Logical distinct counts use decoded values; stored "
          "values remain unchanged."
    )

else:

    html_status = "PASS"
    html_note = "No HTML-escaped values detected."


coverage_rows.append(
    empty_row(
        "WORKBOOK",
        "",
        "HTML-escaped values",
        html_status,
        note=html_note,
        actual=len(html_escaped_values),
    )
)

print(f"HTML-escaped values found: {len(html_escaped_values)}")
print(f"Status: {html_status}")


# ============================================================
# 17. CROSS-SHEET FEATURE NAME CHECK
# ============================================================

print("\nCROSS-SHEET FEATURE NAME CHECK")
print("-" * 80)

feature_match_status = "NOT TESTABLE"
feature_match_note = ""

feature_sheet_1 = "03_Feature_Events"
feature_sheet_2 = "07_Feature_Usage"

if (
    feature_sheet_1 in dataframes
    and feature_sheet_2 in dataframes
    and "feature_name" in dataframes[feature_sheet_1].columns
    and "feature_name" in dataframes[feature_sheet_2].columns
):

    feature_set_1 = get_clean_set(
        dataframes[feature_sheet_1]["feature_name"]
    )

    feature_set_2 = get_clean_set(
        dataframes[feature_sheet_2]["feature_name"]
    )

    if feature_set_1 and feature_set_2:

        only_in_events = sorted(
            feature_set_1 - feature_set_2
        )

        only_in_usage = sorted(
            feature_set_2 - feature_set_1
        )

        feature_match_status = (
            "PASS"
            if not only_in_events and not only_in_usage
            else "ISSUE"
        )

        feature_match_note = (
            f"Only in Feature Events: {only_in_events}; "
            f"Only in Feature Usage: {only_in_usage}"
        )

    else:

        feature_match_note = (
            "Comparison is not testable because at least one "
            "feature_name set is empty."
        )

else:

    feature_match_note = (
        "Required worksheets or feature_name columns are missing."
    )


coverage_rows.append(
    empty_row(
        "CROSS-SHEET",
        "feature_name",
        "Feature names sheet 03 vs sheet 07",
        feature_match_status,
        note=feature_match_note,
    )
)

print(f"Status: {feature_match_status}")
print(feature_match_note)


# ============================================================
# 18. MILESTONE SOURCE EVENT CHECK
# ============================================================

print("\nMILESTONE SOURCE EVENT CHECK")
print("-" * 80)

milestone_status = "NOT TESTABLE"
milestone_note = ""

if (
    "06_Milestones" in dataframes
    and "03_Feature_Events" in dataframes
    and "source_event" in dataframes["06_Milestones"].columns
    and "event_name" in dataframes["03_Feature_Events"].columns
):

    milestone_set = get_clean_set(
        dataframes["06_Milestones"]["source_event"]
    )

    event_name_set = get_clean_set(
        dataframes["03_Feature_Events"]["event_name"]
    )

    if milestone_set and event_name_set:

        unmatched_source_events = sorted(
            milestone_set - event_name_set
        )

        if unmatched_source_events:

            milestone_status = "FOLLOW-UP STEP 14"

            milestone_note = (
                "Some milestone source_event values do not match "
                "event_name values in Feature Events. "
                f"Unmatched values: {unmatched_source_events}. "
                "Record these for investigation in Step 14."
            )

        else:

            milestone_status = "PASS"

            milestone_note = (
                "All milestone source_event values match "
                "event_name values in Feature Events."
            )

    else:

        milestone_note = (
            "Comparison is not testable because at least one "
            "comparison set is empty."
        )

else:

    milestone_note = (
        "Required worksheets or columns are missing."
    )


coverage_rows.append(
    empty_row(
        "CROSS-SHEET",
        "source_event",
        "Milestone source_event vs event_name",
        milestone_status,
        note=milestone_note,
    )
)

print(f"Status: {milestone_status}")
print(milestone_note)


# ============================================================
# 19. OVERALL STATUS
# ============================================================

report_df = pd.DataFrame(report_rows)

coverage_df = pd.DataFrame(coverage_rows)

status_counts = (
    report_df["Status"].value_counts().to_dict()
    if not report_df.empty
    else {}
)

# A NOT TESTABLE row blocks the step only when it belongs to a
# required worksheet-column pair. A NOT TESTABLE result on an
# optional categorical column is recorded but does not block,
# because it does not prevent a required validation.
required_not_testable = [
    row
    for row in report_rows
    if row["Status"] == "NOT TESTABLE"
    and (row["Worksheet"], row["Column"]) in EXPECTED_COLUMNS
]

blocking_issue = (
    status_counts.get("ISSUE", 0) > 0
    or bool(required_not_testable)
)

cross_sheet_issue = (
    feature_match_status in {"ISSUE", "NOT TESTABLE"}
    or milestone_status == "NOT TESTABLE"
)

structural_issue = (
    coverage_status == "ISSUE"
    or named_column_status == "ISSUE"
    or bool(duplicate_header_issues)
)

if (
    blocking_issue
    or cross_sheet_issue
    or structural_issue
):

    overall_status = "ISSUE"

elif milestone_status == "FOLLOW-UP STEP 14":

    overall_status = "FOLLOW-UP REQUIRED"

else:

    overall_status = "PASS"


coverage_df = pd.concat(
    [
        coverage_df,
        pd.DataFrame(
            [
                empty_row(
                    "WORKBOOK",
                    "",
                    "Overall Step 12 status",
                    overall_status,
                    note=(
                        "Overall result based on worksheet coverage, "
                        "named-column coverage, validation checks and "
                        "cross-sheet comparisons. NOT TESTABLE blocks "
                        "only when it belongs to a required "
                        "worksheet-column pair; optional categorical "
                        "columns recorded as NOT TESTABLE do not block."
                        + (
                            " Milestone source_event mismatch recorded "
                            "for investigation in Step 14."
                            if milestone_status == "FOLLOW-UP STEP 14"
                            else ""
                        )
                    ),
                )
            ]
        ),
    ],
    ignore_index=True,
)


# ============================================================
# 20. EXPORT REPORTS
# ============================================================

report_df.to_csv(
    VALUE_REPORT,
    index=False,
    encoding="utf-8-sig",
)

coverage_df.to_csv(
    COVERAGE_REPORT,
    index=False,
    encoding="utf-8-sig",
)


# ============================================================
# 21. FINAL SUMMARY
# ============================================================

print("\n" + "=" * 80)
print("STEP 12 - FINAL SUMMARY")
print("=" * 80)

print(f"Categorical columns inspected: {categorical_columns_inspected}")

print("\nValidation status summary:")

for status, count in sorted(status_counts.items()):

    print(f"{status}: {count}")


print("\nCoverage summary:")

print(f"Worksheet coverage: {coverage_status}")
print(f"Named-column coverage: {named_column_status}")
print(f"Duplicate header issues: {len(duplicate_header_issues)}")
print(
    f"NOT TESTABLE on required columns: "
    f"{len(required_not_testable)}"
)
print(f"HTML-escaped values: {len(html_escaped_values)}")

print(f"Feature-name comparison: {feature_match_status}")
print(f"Milestone comparison: {milestone_status}")

print("\nOVERALL STEP 12 STATUS:", overall_status)

print("\nReports exported successfully:")

print(VALUE_REPORT)
print(COVERAGE_REPORT)

print("\nOriginal workbook was not modified.")

print("=" * 80)
print("STEP 12 COMPLETED")
print("=" * 80)

