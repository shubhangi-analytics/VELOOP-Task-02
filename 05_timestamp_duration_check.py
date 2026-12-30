"""
VELOOP TASK 02 - STEP 5
TIMESTAMP AND DURATION CHECK (PLAN STEP 11) - revised

Reads the raw workbook without modifying it.

Changes from the earlier version:
1. canonical_sheet also matches by numeric prefix (01_ ... 10_), the same
   way the Step 3 and Step 4 scripts resolve worksheet names.
2. A column whose dtype is numeric is marked NOT TESTABLE instead of being
   fed to to_datetime, which would read whole numbers as epoch nanoseconds
   and report every row as a valid timestamp.
3. task_completed_at is matched against the expected missing count from
   Step 3 (4,219) and marked "expected by design" rather than "REVIEW".
4. Samples for REVIEW rows are printed too, so the missing values can be
   classified without opening the workbook.
5. The zero-event session check treats a null session_id as not matched
   (it was counted as zero-event before) and reports it in the note.
6. The duration range thresholds carry a comment naming their source.
"""

import sys
import warnings
import pandas as pd

PATH = "Task02_Data.xlsx"

# From the plan / Decisions Log. Change here if the rule changes.
DURATION_MIN = 20
DURATION_MAX = 470
DURATION_TOLERANCE_SECONDS = 0.000001

# Missing counts expected by design, taken from the Step 3 missing-value check.
EXPECTED_MISSING = {
    ("05_Task_Activity", "task_completed_at"): 4219,
}

S_USERS = "01_Users_1000"
S_SESS = "02_Sessions"
S_EVENTS = "03_Feature_Events"
S_TASKS = "05_Task_Activity"
S_MILE = "06_Milestones"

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
    "10_Event_Data_Quality_Audit"
]


# ============================================================
# 1. TIMESTAMP CONVERSION
# ============================================================

def to_dt(series):

    """Convert timestamp values into datetime format."""

    with warnings.catch_warnings():

        warnings.simplefilter("ignore")

        try:
            return pd.to_datetime(
                series,
                errors="coerce",
                format="mixed"
            )

        except (ValueError, TypeError):

            return pd.to_datetime(
                series,
                errors="coerce"
            )


# ============================================================
# 2. WORKSHEET IDENTIFICATION
# ============================================================

def canonical_sheet(name):

    """Match worksheet names by exact name (case and space ignored)
    or by numeric prefix."""

    norm = str(name).strip().lower()

    for known in KNOWN_SHEETS:

        if norm == known.lower():
            return known

    for known in KNOWN_SHEETS:

        prefix = known.lower().split("_")[0] + "_"

        if norm.startswith(prefix):
            return known

    return str(name).strip()


# ============================================================
# 3. MAIN VALIDATION FUNCTION
# ============================================================

def main(path=PATH, csv_path=None):

    raw = pd.read_excel(path, sheet_name=None)

    sheets = {}
    duplicate_mappings = []

    for name, df in raw.items():

        canonical = canonical_sheet(name)

        df.columns = [
            str(col).strip()
            for col in df.columns
        ]

        if canonical in sheets:

            duplicate_mappings.append(name)

            continue

        sheets[canonical] = df

    users = sheets.get(S_USERS)
    sessions = sheets.get(S_SESS)
    events = sheets.get(S_EVENTS)
    tasks = sheets.get(S_TASKS)
    milestones = sheets.get(S_MILE)

    results = []
    issue_samples = []
    review_samples = []

    # ========================================================
    # 4. RESULT RECORDING
    # ========================================================

    def add(
        check,
        checked,
        violations,
        note="",
        sample=None,
        status_override=None
    ):

        status = status_override or (
            "clean" if violations == 0
            else "ISSUE - review"
        )

        results.append({

            "check": check,

            "rows_checked": int(checked),

            "violations": int(violations),

            "expected": 0,

            "status": status,

            "note": note

        })

        if sample is not None and len(sample):

            if status == "ISSUE - review":

                issue_samples.append(
                    (check, sample.head(5).copy())
                )

            elif status == "REVIEW - classify":

                review_samples.append(
                    (check, sample.head(3).copy())
                )

    # ========================================================
    # 5. SHEET AND COLUMN AVAILABILITY
    # ========================================================

    def require(check, needs):

        missing = []

        for sheet_name, df, col in needs:

            if df is None:

                missing.append(
                    f"{sheet_name} (sheet not found)"
                )

            elif col not in df.columns:

                missing.append(
                    f"{sheet_name}.{col}"
                )

        if missing:

            results.append({

                "check": check,

                "rows_checked": 0,

                "violations": 0,

                "expected": 0,

                "status": "NOT TESTABLE",

                "note": "missing: " + ", ".join(
                    sorted(set(missing))
                )

            })

            return False

        return True

    # ========================================================
    # 6. MISSING AND UNPARSEABLE TIMESTAMP CHECK
    # ========================================================

    def check_timestamp_columns(
        sheet_name,
        df,
        columns,
        label
    ):

        for col in columns:

            check = f"{label}: missing {col}"

            if not require(
                check,
                [(sheet_name, df, col)]
            ):

                continue

            if pd.api.types.is_numeric_dtype(df[col]):

                add(
                    check,
                    len(df),
                    0,
                    note="column is numeric, not a timestamp",
                    status_override="NOT TESTABLE"
                )

                continue

            empty = (
                df[col].isna()
                |
                df[col].astype("string").str.strip().eq("")
            )

            count = int(empty.sum())

            expected = EXPECTED_MISSING.get((sheet_name, col))

            if expected is not None and count == expected:

                add(
                    check,
                    len(df),
                    count,
                    note=f"matches Step 3 expected count ({expected})",
                    status_override="expected by design"
                )

            else:

                add(
                    check,
                    len(df),
                    count,
                    note=(
                        "Review against workflow/data dictionary; "
                        "missing may be expected."
                    ),
                    sample=df.loc[empty],
                    status_override=(
                        "REVIEW - classify" if count else None
                    )
                )

            check = f"{label}: unparseable {col}"

            parsed = to_dt(df[col])

            nonempty = ~empty

            bad = nonempty & parsed.isna()

            add(
                check,
                len(df),
                int(bad.sum()),
                sample=df.loc[bad]
            )

    # ========================================================
    # 7. WORKBOOK INFORMATION
    # ========================================================

    print("=" * 100)

    print("VELOOP TASK 02 - STEP 5: TIMESTAMP AND DURATION CHECK")

    print("=" * 100)

    print(f"\nWorkbook: {path}")

    print(f"Worksheets found: {len(raw)}")

    # ========================================================
    # 8. SESSION TIMESTAMP VALIDATION
    # ========================================================

    check_timestamp_columns(
        S_SESS,
        sessions,
        ["session_start", "session_end"],
        "Sessions"
    )

    if require("session_end before session_start", [
        (S_SESS, sessions, "session_start"),
        (S_SESS, sessions, "session_end")
    ]):

        start = to_dt(sessions.session_start)
        end = to_dt(sessions.session_end)

        valid = start.notna() & end.notna()

        bad = valid & (end < start)

        add(
            "session_end before session_start",
            valid.sum(),
            bad.sum(),
            sample=sessions.loc[bad]
        )

    # ========================================================
    # 9. SESSION DURATION CONSISTENCY
    # ========================================================

    if require(
        "Duration differs from end-start",
        [
            (S_SESS, sessions, "session_start"),
            (S_SESS, sessions, "session_end"),
            (S_SESS, sessions, "session_duration_seconds")
        ]
    ):

        start = to_dt(sessions.session_start)
        end = to_dt(sessions.session_end)

        duration = pd.to_numeric(
            sessions.session_duration_seconds,
            errors="coerce"
        )

        calculated = (end - start).dt.total_seconds()

        valid = (
            start.notna()
            & end.notna()
            & duration.notna()
        )

        bad = valid & (
            (duration - calculated).abs()
            > DURATION_TOLERANCE_SECONDS
        )

        add(
            "Duration differs from end-start",
            valid.sum(),
            bad.sum(),
            note="Duration compared with calculated timestamp difference.",
            sample=sessions.loc[bad]
        )

    # ========================================================
    # 10. MISSING OR INVALID DURATIONS
    # ========================================================

    if require(
        "Missing or non-numeric session durations",
        [(S_SESS, sessions, "session_duration_seconds")]
    ):

        raw_duration = sessions.session_duration_seconds

        duration = pd.to_numeric(
            raw_duration,
            errors="coerce"
        )

        empty = (
            raw_duration.isna()
            |
            raw_duration.astype("string").str.strip().eq("")
        )

        bad = empty | (
            raw_duration.notna() & duration.isna()
        )

        add(
            "Missing or non-numeric session durations",
            len(sessions),
            bad.sum(),
            sample=sessions.loc[bad]
        )

    # ========================================================
    # 11. NEGATIVE DURATIONS
    # ========================================================

    if require(
        "Negative session durations",
        [(S_SESS, sessions, "session_duration_seconds")]
    ):

        duration = pd.to_numeric(
            sessions.session_duration_seconds,
            errors="coerce"
        )

        bad = duration < 0

        add(
            "Negative session durations",
            duration.notna().sum(),
            bad.sum(),
            sample=sessions.loc[bad]
        )

    # ========================================================
    # 12. ZERO-DURATION SESSIONS
    # ========================================================

    if require(
        "Zero-duration sessions",
        [(S_SESS, sessions, "session_duration_seconds")]
    ):

        duration = pd.to_numeric(
            sessions.session_duration_seconds,
            errors="coerce"
        )

        bad = duration == 0

        add(
            "Zero-duration sessions",
            duration.notna().sum(),
            bad.sum(),
            sample=sessions.loc[bad]
        )

    # ========================================================
    # 13. DURATION RANGE
    # ========================================================

    if require(
        "Duration outside expected range",
        [(S_SESS, sessions, "session_duration_seconds")]
    ):

        duration = pd.to_numeric(
            sessions.session_duration_seconds,
            errors="coerce"
        )

        valid = duration.notna()

        bad = valid & (
            (duration < DURATION_MIN)
            |
            (duration > DURATION_MAX)
        )

        add(
            f"Duration outside {DURATION_MIN}-{DURATION_MAX} seconds",
            valid.sum(),
            bad.sum(),
            sample=sessions.loc[bad]
        )

        if valid.any():

            print("\nDURATION SUMMARY")
            print("Minimum:", duration[valid].min())
            print("Maximum:", duration[valid].max())
            print("Median:", duration[valid].median())

    # ========================================================
    # 14. ZERO-EVENT SESSIONS
    # ========================================================

    if require(
        "Zero-event sessions (events_in_session == 0)",
        [(S_SESS, sessions, "events_in_session")]
    ):

        count = pd.to_numeric(
            sessions.events_in_session,
            errors="coerce"
        )

        bad = count == 0

        add(
            "Zero-event sessions (events_in_session == 0)",
            len(sessions),
            bad.sum(),
            sample=sessions.loc[bad]
        )

    # Check actual event records against session IDs.

    if require(
        "Zero-event sessions (no event rows in 03)",
        [
            (S_SESS, sessions, "session_id"),
            (S_EVENTS, events, "session_id")
        ]
    ):

        event_ids = set(
            events.session_id.dropna().unique()
        )

        has_id = sessions.session_id.notna()

        bad = has_id & ~sessions.session_id.isin(event_ids)

        add(
            "Zero-event sessions (no event rows in 03)",
            int(has_id.sum()),
            bad.sum(),
            note="Sessions with a null session_id are excluded here.",
            sample=sessions.loc[bad]
        )

    # ========================================================
    # 15. EVENT TIMESTAMP VALIDATION
    # ========================================================

    check_timestamp_columns(
        S_EVENTS,
        events,
        ["event_datetime"],
        "Events"
    )

    # Events must belong to an existing session.

    if require(
        "Events with session_id not found in Sessions",
        [
            (S_EVENTS, events, "session_id"),
            (S_SESS, sessions, "session_id")
        ]
    ):

        known = set(
            sessions.session_id.dropna().unique()
        )

        bad = (
            events.session_id.isna()
            |
            ~events.session_id.isin(known)
        )

        add(
            "Events with session_id not found in Sessions",
            len(events),
            bad.sum(),
            sample=events.loc[bad]
        )

    # ========================================================
    # 16. EVENTS BEFORE USER REGISTRATION
    # ========================================================

    if require(
        "Events before the user's registration",
        [
            (S_EVENTS, events, "event_datetime"),
            (S_EVENTS, events, "user_id"),
            (S_USERS, users, "registration_datetime"),
            (S_USERS, users, "user_id")
        ]
    ):

        ev = events[
            ["user_id", "event_datetime"]
        ].copy()

        if "event_id" in events.columns:

            ev.insert(0, "event_id", events.event_id)

        ev["event_datetime"] = to_dt(
            ev.event_datetime
        )

        reg = users[
            ["user_id", "registration_datetime"]
        ].copy()

        reg["registration_datetime"] = to_dt(
            reg.registration_datetime
        )

        merged = ev.merge(
            reg,
            on="user_id",
            how="left",
            indicator=True
        )

        valid = (
            merged.event_datetime.notna()
            &
            merged.registration_datetime.notna()
            &
            merged["_merge"].eq("both")
        )

        bad = valid & (
            merged.event_datetime
            < merged.registration_datetime
        )

        add(
            "Events before the user's registration",
            valid.sum(),
            bad.sum(),
            sample=merged.loc[bad]
        )

    # ========================================================
    # 17. EVENTS OUTSIDE THEIR SESSION WINDOW
    # ========================================================

    if require(
        "Events outside their session window",
        [
            (S_EVENTS, events, "event_datetime"),
            (S_EVENTS, events, "session_id"),
            (S_SESS, sessions, "session_start"),
            (S_SESS, sessions, "session_end"),
            (S_SESS, sessions, "session_id")
        ]
    ):

        ev_cols = ["session_id", "event_datetime"]

        if "event_id" in events.columns:

            ev_cols.insert(0, "event_id")

        ev = events[ev_cols].copy()

        ev["event_datetime"] = to_dt(
            ev.event_datetime
        )

        ss = sessions[
            ["session_id", "session_start", "session_end"]
        ].copy()

        ss["session_start"] = to_dt(
            ss.session_start
        )

        ss["session_end"] = to_dt(
            ss.session_end
        )

        merged = ev.merge(
            ss,
            on="session_id",
            how="left",
            indicator=True
        )

        valid = (
            merged.event_datetime.notna()
            &
            merged.session_start.notna()
            &
            merged.session_end.notna()
            &
            merged["_merge"].eq("both")
        )

        bad = valid & (
            (merged.event_datetime < merged.session_start)
            |
            (merged.event_datetime > merged.session_end)
        )

        add(
            "Events outside their session window",
            valid.sum(),
            bad.sum(),
            note="Unmatched session IDs are checked separately.",
            sample=merged.loc[bad]
        )

    # ========================================================
    # 18. TASK TIMESTAMP VALIDATION
    # ========================================================

    check_timestamp_columns(
        S_TASKS,
        tasks,
        [
            "task_viewed_at",
            "task_started_at",
            "task_completed_at"
        ],
        "Tasks"
    )

    # Task completed before started.

    if require(
        "Task completed before started",
        [
            (S_TASKS, tasks, "task_started_at"),
            (S_TASKS, tasks, "task_completed_at")
        ]
    ):

        started = to_dt(tasks.task_started_at)
        completed = to_dt(tasks.task_completed_at)

        valid = started.notna() & completed.notna()

        bad = valid & (completed < started)

        add(
            "Task completed before started",
            valid.sum(),
            bad.sum(),
            sample=tasks.loc[bad]
        )

    # Task completed without starting.

    if require(
        "Task completed but never started",
        [
            (S_TASKS, tasks, "task_started_at"),
            (S_TASKS, tasks, "task_completed_at")
        ]
    ):

        started = to_dt(tasks.task_started_at)
        completed = to_dt(tasks.task_completed_at)

        bad = completed.notna() & started.isna()

        add(
            "Task completed but never started",
            len(tasks),
            bad.sum(),
            sample=tasks.loc[bad]
        )

    # Task started before viewing.

    if require(
        "Task started before viewed",
        [
            (S_TASKS, tasks, "task_viewed_at"),
            (S_TASKS, tasks, "task_started_at")
        ]
    ):

        viewed = to_dt(tasks.task_viewed_at)
        started = to_dt(tasks.task_started_at)

        valid = viewed.notna() & started.notna()

        bad = valid & (started < viewed)

        add(
            "Task started before viewed",
            valid.sum(),
            bad.sum(),
            sample=tasks.loc[bad]
        )

    # Task started without viewing.

    if require(
        "Task started but never viewed",
        [
            (S_TASKS, tasks, "task_viewed_at"),
            (S_TASKS, tasks, "task_started_at")
        ]
    ):

        viewed = to_dt(tasks.task_viewed_at)
        started = to_dt(tasks.task_started_at)

        bad = started.notna() & viewed.isna()

        add(
            "Task started but never viewed",
            len(tasks),
            bad.sum(),
            note="Review whether viewing is mandatory in the task workflow.",
            sample=tasks.loc[bad],
            status_override=(
                "REVIEW - classify" if bad.any() else None
            )
        )

    # ========================================================
    # 19. MILESTONE TIMESTAMP VALIDATION
    # ========================================================

    check_timestamp_columns(
        S_MILE,
        milestones,
        ["milestone_datetime"],
        "Milestones"
    )

    if require(
        "Milestones before the user's registration",
        [
            (S_MILE, milestones, "milestone_datetime"),
            (S_MILE, milestones, "user_id"),
            (S_USERS, users, "registration_datetime"),
            (S_USERS, users, "user_id")
        ]
    ):

        ms = milestones[
            ["user_id", "milestone_datetime"]
        ].copy()

        ms["milestone_datetime"] = to_dt(
            ms.milestone_datetime
        )

        reg = users[
            ["user_id", "registration_datetime"]
        ].copy()

        reg["registration_datetime"] = to_dt(
            reg.registration_datetime
        )

        merged = ms.merge(
            reg,
            on="user_id",
            how="left",
            indicator=True
        )

        valid = (
            merged.milestone_datetime.notna()
            &
            merged.registration_datetime.notna()
            &
            merged["_merge"].eq("both")
        )

        bad = valid & (
            merged.milestone_datetime
            < merged.registration_datetime
        )

        add(
            "Milestones before the user's registration",
            valid.sum(),
            bad.sum(),
            sample=merged.loc[bad]
        )

    # ========================================================
    # 20. USER ACTIVITY TIMESTAMP VALIDATION
    # ========================================================

    check_timestamp_columns(
        S_USERS,
        users,
        [
            "registration_datetime",
            "first_activity_datetime",
            "last_activity_datetime"
        ],
        "Users"
    )

    # First activity before registration.

    if require(
        "first_activity_datetime before registration",
        [
            (S_USERS, users, "registration_datetime"),
            (S_USERS, users, "first_activity_datetime")
        ]
    ):

        reg = to_dt(users.registration_datetime)
        first = to_dt(users.first_activity_datetime)

        valid = reg.notna() & first.notna()

        bad = valid & (first < reg)

        add(
            "first_activity_datetime before registration",
            valid.sum(),
            bad.sum(),
            sample=users.loc[bad]
        )

    # Last activity before first activity.

    if require(
        "last_activity_datetime before first_activity_datetime",
        [
            (S_USERS, users, "first_activity_datetime"),
            (S_USERS, users, "last_activity_datetime")
        ]
    ):

        first = to_dt(users.first_activity_datetime)
        last = to_dt(users.last_activity_datetime)

        valid = first.notna() & last.notna()

        bad = valid & (last < first)

        add(
            "last_activity_datetime before first_activity_datetime",
            valid.sum(),
            bad.sum(),
            sample=users.loc[bad]
        )

    # ========================================================
    # 21. WORKSHEET COVERAGE REPORT
    # ========================================================

    missing_sheets = [
        s for s in KNOWN_SHEETS
        if s not in sheets
    ]

    unexpected_sheets = [
        s for s in sheets
        if s not in KNOWN_SHEETS
    ]

    print("\n" + "=" * 100)

    print("WORKSHEET COVERAGE CHECK")

    print("=" * 100)

    print("Expected worksheets:", len(KNOWN_SHEETS))
    print("Actual worksheets:", len(raw))
    print("Missing worksheets:", missing_sheets or "None")
    print("Unexpected worksheets:", unexpected_sheets or "None")
    print("Duplicate worksheet mappings:", duplicate_mappings or "None")

    # ========================================================
    # 22. FINAL VALIDATION REPORT
    # ========================================================

    report = pd.DataFrame(results)

    print("\n" + "=" * 115)

    print("TIMESTAMP AND DURATION VALIDATION SUMMARY")

    print("=" * 115)

    print(
        f"{'Check':<58} "
        f"{'Rows':>8} "
        f"{'Issues':>8} "
        f"{'Status':<20} "
        f"Note"
    )

    print("-" * 115)

    for row in results:

        print(
            f"{row['check']:<58} "
            f"{row['rows_checked']:>8,} "
            f"{row['violations']:>8,} "
            f"{row['status']:<20} "
            f"{row['note']}"
        )

    clean = sum(
        r["status"] == "clean"
        for r in results
    )

    issue_count = sum(
        r["status"] == "ISSUE - review"
        for r in results
    )

    review_count = sum(
        r["status"] == "REVIEW - classify"
        for r in results
    )

    expected_count = sum(
        r["status"] == "expected by design"
        for r in results
    )

    not_testable = sum(
        r["status"] == "NOT TESTABLE"
        for r in results
    )

    print("\n" + "=" * 90)

    print("RESULT (PLAN STEP 11)")

    print("=" * 90)

    print(f"Total checks: {len(results)}")
    print(f"Clean: {clean}")
    print(f"Expected by design: {expected_count}")
    print(f"Issues: {issue_count}")
    print(f"Review classification: {review_count}")
    print(f"Not testable: {not_testable}")

    if issue_count == 0:

        print(
            "\nNo rule-based timestamp/duration violations were detected."
        )

    if review_count:

        print(
            "Some missing/optional values need classification "
            "using the data dictionary."
        )

    if not_testable:

        print(
            "Some checks could not run because required "
            "sheets or columns were missing."
        )

    # ========================================================
    # 23. ISSUE DETAILS
    # ========================================================

    if issue_samples:

        print("\n" + "=" * 90)

        print("ISSUE DETAILS (UP TO 5 SAMPLE ROWS PER CHECK)")

        print("=" * 90)

        for label, sample in issue_samples:

            print(f"\n{label}")

            print(
                sample.to_string(
                    index=False,
                    max_cols=20
                )
            )

    if review_samples:

        print("\n" + "=" * 90)

        print("REVIEW SAMPLES (UP TO 3 SAMPLE ROWS PER CHECK)")

        print("=" * 90)

        for label, sample in review_samples:

            print(f"\n{label}")

            print(
                sample.to_string(
                    index=False,
                    max_cols=20
                )
            )

    # ========================================================
    # 24. OPTIONAL CSV EXPORT
    # ========================================================

    if csv_path:

        report.to_csv(
            csv_path,
            index=False
        )

        print(f"\nCSV report saved to: {csv_path}")

    print("\nTimestamp and duration validation completed.")
    print("Original Excel workbook remains unchanged.")


# ============================================================
# 25. SCRIPT EXECUTION
# ============================================================

if __name__ == "__main__":

    input_path = (
        sys.argv[1]
        if len(sys.argv) > 1
        else PATH
    )

    output_csv = (
        sys.argv[2]
        if len(sys.argv) > 2
        else None
    )

    main(input_path, output_csv)

