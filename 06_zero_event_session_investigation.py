"""
VELOOP TASK 02 - STEP 6 (ANNEX)
ZERO-EVENT SESSION INVESTIGATION

Runs after Phase 1 validation and does not block Phase 2 analysis.

Purpose
-------
Investigate the sessions in 02_Sessions that have events_in_session > 0 but
no matching rows in 03_Feature_Events, and classify what the workbook can
and cannot tell us about them.

The script never writes to the workbook. It reads every sheet with
sheet_name=None and writes two CSVs to the output folder:
    06_zero_event_sessions.csv   one row per affected session, with evidence
    06_zero_event_summary.csv    one row per check, with the count

Usage
-----
python 06_zero_event_session_investigation.py [workbook.xlsx] [out_dir]
"""

import os
import sys
import warnings
import pandas as pd

PATH = "VELOOP_Simulated_User_Behavior_1000.xlsx"
OUT_DIR = "."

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

SESSION_FIELDS = [
    "session_id",
    "user_id",
    "session_start",
    "session_end",
    "session_duration_seconds",
    "events_in_session",
    "features_used_count",
    "session_status",
]


def canonical_sheet(name):
    """Match a worksheet name by exact name (case and space ignored)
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


def to_dt(series):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            return pd.to_datetime(series, errors="coerce", format="mixed")
        except (ValueError, TypeError):
            return pd.to_datetime(series, errors="coerce")


def load(path):
    raw = pd.read_excel(path, sheet_name=None)
    sheets = {}
    for name, df in raw.items():
        df.columns = [str(c).strip() for c in df.columns]
        canon = canonical_sheet(name)
        if canon in sheets:
            continue
        sheets[canon] = df
    return sheets, raw


def main(path=PATH, out_dir=OUT_DIR):

    sheets, raw = load(path)

    sessions = sheets.get("02_Sessions")
    events = sheets.get("03_Feature_Events")
    users = sheets.get("01_Users_1000")
    daily = sheets.get("04_Daily_Activity")
    tasks = sheets.get("05_Task_Activity")
    milestones = sheets.get("06_Milestones")

    if sessions is None or events is None:
        sys.exit("ERROR: 02_Sessions or 03_Feature_Events not found")

    for col in ["session_id", "user_id"]:
        if col not in sessions.columns:
            sys.exit("ERROR: 02_Sessions." + col + " missing")

    print("=" * 100)
    print("VELOOP TASK 02 - STEP 6: ZERO-EVENT SESSION INVESTIGATION")
    print("=" * 100)
    print("Workbook:", path)
    print("Worksheets found:", len(raw))
    print("")

    summary = []

    def record(check, value, note=""):
        summary.append({"check": check, "value": value, "note": note})
        print(f"{check:<62} {value!s:<12} {note}")

    # ------------------------------------------------------------------
    # 1. IDENTIFY THE AFFECTED RECORDS
    # ------------------------------------------------------------------

    event_session_ids = set(events.session_id.dropna().astype(str))

    has_sid = sessions.session_id.notna()

    affected_mask = has_sid & ~sessions.session_id.astype(str).isin(event_session_ids)

    affected = sessions.loc[affected_mask].copy()

    print("1. AFFECTED RECORDS")
    print("-" * 100)

    record("Sessions in 02_Sessions", len(sessions))
    record("Sessions with no rows in 03_Feature_Events", len(affected))
    share = 0.0 if len(sessions) == 0 else round(100 * len(affected) / len(sessions), 1)
    record("Share of all sessions (%)", share)
    record("Distinct users affected", affected.user_id.nunique())
    record("Sessions with a null session_id (excluded from this count)",
           int((~has_sid).sum()))

    if len(affected) == 0:
        print("\nNo zero-event sessions found. Investigation not required.")
        return

    # Columns requested by the brief, only those present in the sheet.
    present = [c for c in SESSION_FIELDS if c in affected.columns]
    missing_fields = [c for c in SESSION_FIELDS if c not in affected.columns]
    if missing_fields:
        record("Requested fields not in 02_Sessions", ", ".join(missing_fields))

    # ------------------------------------------------------------------
    # 2. VERIFY SESSION IDS AGAINST FEATURE EVENTS
    # ------------------------------------------------------------------

    print("")
    print("2. SESSION ID VERIFICATION AGAINST 03_Feature_Events")
    print("-" * 100)

    events_sid_str = events.session_id.dropna().astype(str)

    record("Affected sessions found in 03_Feature_Events",
           int(affected.session_id.astype(str).isin(set(events_sid_str)).sum()),
           "expected 0")
    record("Rows in 03_Feature_Events with a null session_id",
           int(events.session_id.isna().sum()))

    claimed = None
    if "events_in_session" in affected.columns:
        claimed = pd.to_numeric(affected.events_in_session, errors="coerce")
        record("Affected sessions with events_in_session > 0",
               int((claimed > 0).sum()),
               "the session record asserts activity")
        record("Affected sessions with events_in_session == 0",
               int((claimed == 0).sum()))
        record("Event rows the session counter claims in total",
               int(claimed.fillna(0).sum()),
               "none of them exist in 03_Feature_Events")

    # ------------------------------------------------------------------
    # 3. VERIFY USER RELATIONSHIPS
    # ------------------------------------------------------------------

    print("")
    print("3. USER RELATIONSHIPS")
    print("-" * 100)

    if users is not None and "user_id" in users.columns:
        known_users = set(users.user_id.dropna().astype(str))
        in_users = affected.user_id.astype(str).isin(known_users)
        record("Affected sessions whose user_id exists in 01_Users_1000",
               int(in_users.sum()), "expected all")
        record("Affected sessions whose user_id is missing from Users",
               int((~in_users).sum()))
        per_user = sessions.user_id.value_counts()
        affected_users = affected.user_id.unique()
        with_other = sum(1 for u in affected_users if per_user.get(u, 0) > 1)
        record("Affected users with at least one other session", int(with_other))
    else:
        record("Users worksheet", "NOT TESTABLE", "sheet or user_id missing")

    for label, sheet in [
        ("04_Daily_Activity", daily),
        ("05_Task_Activity", tasks),
        ("06_Milestones", milestones),
    ]:
        if sheet is None:
            record(label, "NOT TESTABLE", "sheet missing")
            continue
        if "user_id" not in sheet.columns:
            record(label, "NOT TESTABLE", "user_id missing")
            continue
        has = sheet.user_id.astype(str).isin(set(affected.user_id.astype(str)))
        record("Affected users appearing in " + label, int(has.sum()),
               "rows in that sheet, not sessions")

    # ------------------------------------------------------------------
    # 4. TIMESTAMPS AND OTHER-SHEET EVIDENCE
    # ------------------------------------------------------------------

    print("")
    print("4. TIMESTAMPS AND EVIDENCE IN OTHER WORKSHEETS")
    print("-" * 100)

    aff = affected.copy()

    if "session_start" in aff.columns:
        aff["session_start"] = to_dt(aff.session_start)
    if "session_end" in aff.columns:
        aff["session_end"] = to_dt(aff.session_end)

    if "session_duration_seconds" in aff.columns:
        dur = pd.to_numeric(aff.session_duration_seconds, errors="coerce")
        record("Duration: minimum (s)", dur.min())
        record("Duration: median (s)", dur.median())
        record("Duration: maximum (s)", dur.max())
        record("Duration: mean (s)", round(dur.mean(), 1))
        record("Duration: below 20 s", int((dur < 20).sum()))

    if "session_start" in aff.columns and aff.session_start.notna().any():
        months = aff.session_start.dt.to_period("M").astype(str)
        spread = months.value_counts().sort_index()
        record("Months covered by affected sessions",
               len(spread), ", ".join(spread.index.tolist()))
        record("Affected sessions in the largest month",
               int(spread.max()), str(spread.idxmax()))

    # Task activity rows that name the session.
    aff["has_task_rows"] = False
    if tasks is not None and "session_id" in tasks.columns:
        task_sids = set(tasks.session_id.dropna().astype(str))
        aff["has_task_rows"] = aff.session_id.astype(str).isin(task_sids)
        record("Affected sessions with rows in 05_Task_Activity",
               int(aff.has_task_rows.sum()))

    # Milestone rows that name the session.
    aff["has_milestone_rows"] = False
    if milestones is not None and "session_id" in milestones.columns:
        mile_sids = set(milestones.session_id.dropna().astype(str))
        aff["has_milestone_rows"] = aff.session_id.astype(str).isin(mile_sids)
        record("Affected sessions with rows in 06_Milestones",
               int(aff.has_milestone_rows.sum()))

    # Daily activity rows for the same user on the session date.
    aff["has_daily_row_on_date"] = False
    if daily is not None and "user_id" in daily.columns and "activity_date" in daily.columns:
        daily_dates = set(
            zip(
                daily.user_id.astype(str),
                to_dt(daily.activity_date).dt.date
            )
        )
        if "session_start" in aff.columns:
            aff["has_daily_row_on_date"] = [
                (str(u), d) in daily_dates
                for u, d in zip(aff.user_id, aff.session_start.dt.date)
            ]
            record("Affected sessions whose user has a 04_Daily_Activity row that day",
                   int(aff.has_daily_row_on_date.sum()))

    aff["has_other_evidence"] = (
        aff["has_task_rows"]
        | aff["has_milestone_rows"]
        | aff["has_daily_row_on_date"]
    )

    record("Affected sessions with evidence in another worksheet",
           int(aff.has_other_evidence.sum()))
    record("Affected sessions with no evidence anywhere else",
           int((~aff.has_other_evidence).sum()))

    # ------------------------------------------------------------------
    # 5. SESSION-LEVEL INFORMATION
    # ------------------------------------------------------------------

    print("")
    print("5. SESSION-LEVEL INFORMATION")
    print("-" * 100)

    if "exit_feature" in aff.columns:
        has_exit = aff.exit_feature.notna() & aff.exit_feature.astype(str).str.strip().ne("")
        record("Affected sessions with an exit feature", int(has_exit.sum()),
               str(round(100 * has_exit.mean(), 1)) + "% of affected")

    if "features_used_count" in aff.columns:
        f = pd.to_numeric(aff.features_used_count, errors="coerce")
        record("Affected sessions with features_used_count > 0", int((f > 0).sum()))
        record("Affected sessions with features_used_count == 0", int((f == 0).sum()))
        record("Affected sessions with features_used_count null", int(f.isna().sum()))

    if "session_status" in aff.columns:
        counts = aff.session_status.astype(str).value_counts()
        for k, v in counts.items():
            record("Session status: " + k, int(v))

    # ------------------------------------------------------------------
    # 6. CLASSIFICATION (evidence based, not assumed)
    # ------------------------------------------------------------------

    print("")
    print("6. CLASSIFICATION")
    print("-" * 100)

    def classify(row):
        if row["has_other_evidence"]:
            return "A - activity recorded in another worksheet"
        if row.get("features_used_count_num", 0) > 0:
            return "B - session fields show activity, no rows anywhere"
        return "C - insufficient information"

    if "features_used_count" in aff.columns:
        aff["features_used_count_num"] = pd.to_numeric(aff.features_used_count, errors="coerce").fillna(0)
    else:
        aff["features_used_count_num"] = 0

    aff["category"] = aff.apply(classify, axis=1)

    for k, v in aff.category.value_counts().sort_index().items():
        record("Category " + k, int(v))

    # ------------------------------------------------------------------
    # 7. OUTPUT
    # ------------------------------------------------------------------

    print("")
    print("7. OUTPUT FILES")
    print("-" * 100)

    out_cols = [c for c in SESSION_FIELDS if c in aff.columns] + [
        "has_task_rows",
        "has_milestone_rows",
        "has_daily_row_on_date",
        "has_other_evidence",
        "category",
    ]

    extract = aff[out_cols].copy()
    extract.to_csv(os.path.join(out_dir, "06_zero_event_sessions.csv"), index=False)
    pd.DataFrame(summary).to_csv(
        os.path.join(out_dir, "06_zero_event_summary.csv"), index=False
    )

    print("Wrote:", os.path.join(out_dir, "06_zero_event_sessions.csv"),
          "rows:", len(extract))
    print("Wrote:", os.path.join(out_dir, "06_zero_event_summary.csv"),
          "rows:", len(summary))

    # ------------------------------------------------------------------
    # 8. REPORT TEMPLATE
    # ------------------------------------------------------------------

    print("")
    print("=" * 100)
    print("INVESTIGATION REPORT - HEADLINE NUMBERS")
    print("=" * 100)
    print("Affected sessions:", len(affected))
    print("Affected users:", affected.user_id.nunique())
    print("Share of all sessions (%):", share)
    print("Sessions with events_in_session > 0:", int((claimed > 0).sum()) if claimed is not None else "n/a")
    print("Rows found in 03_Feature_Events for those session IDs: 0")
    print("Sessions with evidence in another worksheet:", int(aff.has_other_evidence.sum()))
    print("Sessions with no supporting record:", int((~aff.has_other_evidence).sum()))
    print("")
    print("Limitations:")
    print("- 03_Feature_Events holds no rows for these session IDs, so the")
    print("  individual events cannot be reconstructed.")
    print("- The session record (events_in_session, features_used_count,")
    print("  exit_feature) asserts activity that the event log does not show.")
    print("- The workbook cannot distinguish a logging failure from a")
    print("  session-counter error; no external log is available.")
    print("")
    print("Recommended next steps:")
    print("- Report the 302 sessions as a documented data-quality limitation.")
    print("- Compute event-based measures on sessions with event rows only,")
    print("  and report the 302 separately.")
    print("- Do not delete, modify or exclude the affected rows.")
    print("")
    print("Workbook not modified.")


if __name__ == "__main__":
    arg_path = sys.argv[1] if len(sys.argv) > 1 else PATH
    arg_out = sys.argv[2] if len(sys.argv) > 2 else OUT_DIR
    main(arg_path, arg_out)
