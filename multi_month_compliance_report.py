"""Create a compliance issue summary across a selectable range of months.

By default, the script reads active.xlsx and hours.xlsx from the same folder,
analyzes July through October 2026, and writes a separate Excel report there.
It does not archive, move, rename, or overwrite the input files.
"""

from __future__ import annotations

import argparse
import calendar
from datetime import date, datetime, time, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo


PILOTS = {
    "NEUROSURG-Neurological Surgery-ACGME",
    "Imaging-Diagnostic Radiology-ACGME",
    "MED-Pulmonary Disease & Critical Care Medicine-ACGME",
    "RAD-Radiation Oncology-ACGME",
    "PEDS-Pediatric Medicine-ACGME",
    "Surgery-Advanced GI MIS/Bariatric",
    "MED-Hospice & Palliative Care Medicine-ACGME",
    "OB/GYN-Obstetrics & Gynecology-ACGME",
    "MED-Rheumatology-ACGME",
    "MED-Rheumatology-Research",
}

DEFAULT_START_MONTH = "2026-07"
DEFAULT_END_MONTH = "2026-10"


def parse_month(value: str) -> date:
    """Parse a YYYY-MM month argument and return its first day."""
    try:
        return datetime.strptime(value, "%Y-%m").date().replace(day=1)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            f"Invalid month {value!r}; use YYYY-MM, for example 2026-07."
        ) from exc


def month_end(month_start: date) -> date:
    return date(
        month_start.year,
        month_start.month,
        calendar.monthrange(month_start.year, month_start.month)[1],
    )


def normalize_email(series: pd.Series) -> pd.Series:
    return series.astype("string").str.strip().str.lower().replace("", pd.NA)


def sunday_week_start(day: date) -> date:
    return day - timedelta(days=(day.weekday() + 1) % 7)


def make_weeks(start_day: date, end_day: date) -> list[tuple[date, date]]:
    """Return Sunday-Saturday weeks that overlap the requested date range."""
    first = sunday_week_start(start_day)
    weeks = []
    current = first
    while current <= end_day:
        weeks.append((current, current + timedelta(days=6)))
        current += timedelta(days=7)
    return weeks


def format_week(start: date, end: date) -> str:
    return f"{start:%Y-%m-%d} to {end:%Y-%m-%d}"


def read_and_prepare(active_path: Path, hours_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    active = pd.read_excel(active_path)
    hours = pd.read_excel(hours_path)

    required_active = {
        "Last Name",
        "First Name",
        "Program",
        "Status",
        "Person's Primary E-Mail Address",
        "Person's Coordinator Email",
    }
    required_hours = {
        "Person",
        "Program",
        "Work Type",
        "Start Date/Time",
        "End Date/Time",
        "In Violation",
        "Rules Violated",
        "Person's Primary E-Mail Address",
        "Person's Coordinator Email",
    }
    missing_active = required_active - set(active.columns)
    missing_hours = required_hours - set(hours.columns)
    if missing_active or missing_hours:
        details = []
        if missing_active:
            details.append("active.xlsx is missing: " + ", ".join(sorted(missing_active)))
        if missing_hours:
            details.append("hours.xlsx is missing: " + ", ".join(sorted(missing_hours)))
        raise ValueError("The downloaded spreadsheets do not have the expected columns. " + " ".join(details))

    active = active.copy()
    active["Trainee Email"] = normalize_email(active["Person's Primary E-Mail Address"])
    active["Program Admin Email"] = normalize_email(active["Person's Coordinator Email"])
    active["Trainee First Name"] = active["First Name"].astype("string").str.strip()
    active["Trainee Last Name"] = active["Last Name"].astype("string").str.strip()
    # Follow the existing monthly report's exclusion of Chief Residents.
    active = active[active["Status"].astype("string").str.strip().ne("Chief Resident")]
    active = active.dropna(subset=["Trainee Email"])
    active = active.drop_duplicates(subset=["Trainee Email"], keep="first")

    hours = hours.copy()
    hours["Trainee Email"] = normalize_email(hours["Person's Primary E-Mail Address"])
    hours["Program Admin Email"] = normalize_email(hours["Person's Coordinator Email"])
    hours["Actual Start"] = pd.to_datetime(hours["Start Date/Time"], errors="coerce")
    hours["Actual End"] = pd.to_datetime(hours["End Date/Time"], errors="coerce")
    hours["In Violation"] = hours["In Violation"].astype("string").str.strip().str.lower()

    # Use current active.xlsx as the authoritative population for all issues.
    active_emails = set(active["Trainee Email"].dropna())
    hours = hours[hours["Trainee Email"].isin(active_emails)].copy()
    return active, hours


def build_report(
    active: pd.DataFrame,
    hours: pd.DataFrame,
    start_day: date,
    end_day: date,
    pilot_only: bool,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    weeks = make_weeks(start_day, end_day)
    active_info = active.set_index("Trainee Email").to_dict(orient="index")
    active_emails = set(active_info)

    resq_emails: set[str] = set()
    violation_messages: dict[str, set[str]] = {}
    missing_weeks: dict[str, set[str]] = {}

    for week_start, week_end in weeks:
        week_start_dt = pd.Timestamp(datetime.combine(week_start, time.min))
        week_end_dt = pd.Timestamp(datetime.combine(week_end, time.max))
        in_week = hours["Actual Start"].between(week_start_dt, week_end_dt, inclusive="both")
        week_hours = hours.loc[in_week].copy()

        # Missing-hours and partial-coverage checks use complete Sunday-Saturday weeks.
        emails_with_entries = set(week_hours["Trainee Email"].dropna())
        label = format_week(week_start, week_end)
        for email in active_emails - emails_with_entries:
            missing_weeks.setdefault(email, set()).add(label)

        if not week_hours.empty:
            # Count distinct calendar dates covered by shifts, clipped to this week.
            covered_days: dict[str, set[date]] = {}
            for _, row in week_hours.iterrows():
                email = row["Trainee Email"]
                shift_start = row["Actual Start"]
                shift_end = row["Actual End"]
                if pd.isna(shift_start):
                    continue
                if pd.isna(shift_end) or shift_end < shift_start:
                    shift_end = shift_start
                first_day = max(shift_start.date(), week_start)
                last_day = min(shift_end.date(), week_end)
                if last_day < first_day:
                    continue
                covered_days.setdefault(email, set()).update(
                    first_day + timedelta(days=offset)
                    for offset in range((last_day - first_day).days + 1)
                )
            for email, days in covered_days.items():
                if len(days) < 4:
                    missing_weeks.setdefault(email, set()).add(label)

        # ResQ and violation entries must themselves start inside the selected dates.
        in_requested_dates = week_hours["Actual Start"].dt.date.between(start_day, end_day)
        scoped = week_hours.loc[in_requested_dates]
        resq_rows = scoped[scoped["Work Type"].astype("string").str.contains("ResQ", case=False, na=False)]
        resq_emails.update(resq_rows["Trainee Email"].dropna().tolist())

        violation_rows = scoped[scoped["In Violation"].isin(["yes", "y"])]
        for _, row in violation_rows.iterrows():
            email = row["Trainee Email"]
            start = row["Actual Start"]
            rules = row["Rules Violated"]
            message = f"{start:%m/%d/%Y} {'' if pd.isna(rules) else str(rules).strip()}".strip()
            violation_messages.setdefault(email, set()).add(message)

    issue_emails = resq_emails | set(violation_messages) | set(missing_weeks)
    rows = []
    for email in sorted(issue_emails):
        info = active_info[email]
        program = info.get("Program")
        if pilot_only and program not in PILOTS:
            continue
        rows.append(
            {
                "Trainee Email": email,
                "Trainee First Name": info.get("Trainee First Name"),
                "Trainee Last Name": info.get("Trainee Last Name"),
                "Program": program,
                "Program Admin Email": info.get("Program Admin Email"),
                "ResQ Violations": "Yes" if email in resq_emails else pd.NA,
                "Violations": "; ".join(sorted(violation_messages.get(email, set()))) or pd.NA,
                "Week(s) of Missing Hours": "; ".join(sorted(missing_weeks.get(email, set()))) or pd.NA,
            }
        )

    columns = [
        "Trainee Email",
        "Trainee First Name",
        "Trainee Last Name",
        "Program",
        "Program Admin Email",
        "ResQ Violations",
        "Violations",
        "Week(s) of Missing Hours",
    ]
    report = pd.DataFrame(rows, columns=columns)
    if report.empty:
        counts = pd.DataFrame(columns=["Program", "Trainees with Issues"])
    else:
        counts = (
            report.groupby("Program", dropna=False)["Trainee Email"]
            .nunique()
            .rename("Trainees with Issues")
            .reset_index()
            .sort_values("Program", na_position="last")
        )
    return report, counts


def write_report(
    report: pd.DataFrame,
    counts: pd.DataFrame,
    start_month: date,
    end_month: date,
    output_path: Path,
) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        report.to_excel(writer, sheet_name="Issues", index=False)
        counts.to_excel(writer, sheet_name="Program Counts", index=False)
        info = pd.DataFrame(
            {
                "Setting": ["Start month", "End month", "Date range", "Week definition"],
                "Value": [
                    start_month.strftime("%Y-%m"),
                    end_month.strftime("%Y-%m"),
                    f"{start_month:%Y-%m-%d} through {month_end(end_month):%Y-%m-%d}",
                    "Sunday through Saturday; weeks overlapping the range are included",
                ],
            }
        )
        info.to_excel(writer, sheet_name="Report Info", index=False)

    workbook = load_workbook(output_path)
    for sheet_name, table_name in [
        ("Issues", "IssuesTable"),
        ("Program Counts", "ProgramCountsTable"),
        ("Report Info", "ReportInfoTable"),
    ]:
        sheet = workbook[sheet_name]
        if sheet.max_column and sheet.max_row:
            ref = f"A1:{sheet.cell(sheet.max_row, sheet.max_column).coordinate}"
            table = Table(displayName=table_name, ref=ref)
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
            sheet.add_table(table)
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
    workbook.save(output_path)
    workbook.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Create one compliance issue report across a range of months."
    )
    parser.add_argument("--start-month", type=parse_month, default=parse_month(DEFAULT_START_MONTH), help="First month, YYYY-MM (default: 2026-07).")
    parser.add_argument("--end-month", type=parse_month, default=parse_month(DEFAULT_END_MONTH), help="Last month, YYYY-MM, inclusive (default: 2026-10).")
    parser.add_argument("--active", type=Path, help="Path to active.xlsx (default: next to this script).")
    parser.add_argument("--hours", type=Path, help="Path to hours.xlsx (default: next to this script).")
    parser.add_argument("--output", type=Path, help="Output .xlsx path (default: next to this script).")
    parser.add_argument(
        "--all-programs",
        action="store_true",
        help="Include all programs. By default, match the existing monthly report's pilot-program scope.",
    )
    args = parser.parse_args()

    if args.end_month < args.start_month:
        parser.error("--end-month must be the same as or later than --start-month.")

    script_dir = Path(__file__).resolve().parent
    active_path = (args.active or script_dir / "active.xlsx").resolve()
    hours_path = (args.hours or script_dir / "hours.xlsx").resolve()
    start_day = args.start_month
    end_day = month_end(args.end_month)
    output_path = (args.output or script_dir / (
        f"multi_month_compliance_email_list_{args.start_month:%Y_%m}_to_{args.end_month:%Y_%m}.xlsx"
    )).resolve()

    for path in (active_path, hours_path):
        if not path.is_file():
            parser.error(f"Input file not found: {path}")
    if output_path in {active_path, hours_path}:
        parser.error("The output path cannot overwrite active.xlsx or hours.xlsx.")

    active, hours = read_and_prepare(active_path, hours_path)
    report, counts = build_report(
        active=active,
        hours=hours,
        start_day=start_day,
        end_day=end_day,
        pilot_only=not args.all_programs,
    )
    write_report(report, counts, args.start_month, args.end_month, output_path)
    scope = "all current active programs" if args.all_programs else "the existing pilot programs"
    print(f"Created: {output_path}")
    print(f"Date range: {start_day:%Y-%m-%d} through {end_day:%Y-%m-%d}")
    print(f"Roster: current active.xlsx; report scope: {scope}")
    print(f"Trainees with one or more issues: {len(report)}")


if __name__ == "__main__":
    main()
