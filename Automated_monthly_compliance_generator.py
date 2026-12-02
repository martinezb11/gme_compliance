"""VM-ready monthly work-hours compliance generator.

Reads the newest archived active-trainee and work-hours CSV exports, then creates
the prior month's compliance workbook.
"""

import gc
import logging
import os
import re
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from dotenv import load_dotenv

load_dotenv(Path(__file__).resolve().parent / ".env")

# ---------- CONFIG ----------
folder_path = os.environ["FOLDER_PATH_gme_compliance"]
old_file_folder_path = os.path.join(folder_path, "past_lists")
active_file_folder = Path(old_file_folder_path) / "old_active_list"
hours_file_folder = Path(old_file_folder_path) / "old_hours_list"
BUSINESS_TIMEZONE = ZoneInfo("America/Los_Angeles")

PILOT_ONLY = True
PILOTS = [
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
]
OUTPUT_PREFIX = "monthly_compliance_email_list"

DROP_COLUMNS = ["departmentid", "defaultrotationlocationid", "personid"]

HOURS_COLS_NEW = [
    "Person's National Provider Identifier", "Person", "Status", "Program",
    "Work Type", "Actual Start", "Actual End", "Actual Hours Worked",
    "Rotation", "Rotation Start Date", "Rotation End Date", "Source",
    "Resident Approved", "Administrator Approved", "Institution/Location",
    "In Violation", "Violation(s)", "Rules Violated", "Comment", "Comment By",
    "Last Update", "Date Logged", "Program Admin Email", "Trainee Email",
    "Person's Program Coordinator", "Person's Program Director",
    "Program Director Email", "Trainee Last Name", "Trainee First Name",
]

ACTIVE_COLS_NEW = [
    "ID Number", "Trainee Last Name", "Trainee First Name", "Middle Name",
    "Person's National Provider Identifier", "Trainee Email",
    "Department/Division", "Program", "Person's Program Director",
    "Program Director Email", "Status", "Person's Program Start Date",
    "Person's Program End Date", "Program Admin Email",
    "Person's Program Coordinator",
]

OUTPUT_COLUMNS = [
    "Trainee Email", "Trainee First Name", "Trainee Last Name", "Program",
    "Program Admin Email", "ResQ Violations", "Violations",
    "Week(s) of Missing Hours",
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler("monthly_compliance.log"), logging.StreamHandler()],
)


# ---------- Input utilities ----------
def business_now():
    return datetime.now(BUSINESS_TIMEZONE).replace(tzinfo=None)


def ensure_dirs():
    os.makedirs(old_file_folder_path, exist_ok=True)
    os.makedirs(os.path.join(old_file_folder_path, "old_active_list"), exist_ok=True)
    os.makedirs(os.path.join(old_file_folder_path, "old_hours_list"), exist_ok=True)
    os.makedirs(os.path.join(old_file_folder_path, "old_compliance_list"), exist_ok=True)


def find_latest_archived_file(input_folder, filename_prefix):
    filename_pattern = re.compile(
        rf"^{re.escape(filename_prefix)}_(\d{{2}})_(\d{{2}})_(\d{{4}})"
        rf"(?:_(\d{{6}}))?\.csv$",
        re.IGNORECASE,
    )
    dated_matches = []
    for file in input_folder.iterdir() if input_folder.exists() else []:
        match = filename_pattern.match(file.name)
        if not match:
            continue
        month, day, year, time_suffix = match.groups()
        try:
            file_date = datetime.strptime(
                f"{month}_{day}_{year}", "%m_%d_%Y"
            ).date()
        except ValueError:
            logging.warning("Ignoring file with invalid date: %s", file)
            continue
        dated_matches.append((file_date, time_suffix or "000000", file))

    if not dated_matches:
        raise FileNotFoundError(
            f"No {filename_prefix}_MM_DD_YYYY.csv files found in {input_folder}"
        )
    selected_file = max(dated_matches, key=lambda item: (item[0], item[1]))[2]
    logging.info("Using input file: %s", selected_file)
    return selected_file


def read_inputs():
    active_file = find_latest_archived_file(active_file_folder, "active")
    hours_file = find_latest_archived_file(hours_file_folder, "hours")

    active = pd.read_csv(active_file).drop(columns=DROP_COLUMNS)
    hours = pd.read_csv(hours_file).drop(columns=DROP_COLUMNS)
    active = active[active["Person's Primary E-Mail Address"].notna()].copy()
    return active, hours, active_file, hours_file


def validate_column_count(df, expected_columns, label):
    if len(df.columns) != len(expected_columns):
        raise ValueError(
            f"{label} export has {len(df.columns)} columns after preparation; "
            f"expected {len(expected_columns)}. Check the SFTP export schema."
        )


def parse_mixed_datetime(series):
    cleaned = series.astype("string").str.strip()
    try:
        return pd.to_datetime(cleaned, format="mixed", errors="coerce")
    except ValueError:
        return pd.to_datetime(cleaned, errors="coerce")


def normalize_and_clean(active, hours):
    split_names = hours["Person"].astype("string").str.strip().str.split(
        r"\s{2,}", n=1, expand=True, regex=True
    )
    if split_names.shape[1] < 2:
        split_names = hours["Person"].astype("string").str.split(",", n=1, expand=True)
    hours[["Trainee Last Name", "Trainee First Name"]] = split_names.iloc[:, :2]

    validate_column_count(hours, HOURS_COLS_NEW, "Work-hours")
    validate_column_count(active, ACTIVE_COLS_NEW, "Active-trainee")
    hours.columns = HOURS_COLS_NEW
    active.columns = ACTIVE_COLS_NEW

    for df, col in [
        (hours, "Trainee Email"),
        (active, "Trainee Email"),
        (hours, "Program Admin Email"),
        (active, "Program Admin Email"),
        (active, "Program Director Email"),
    ]:
        df[col] = df[col].astype("string").str.strip().str.lower()

    active = active[active["Status"] != "Chief Resident"].copy()
    for column in ["Actual Start", "Actual End", "Date Logged", "Last Update"]:
        hours[column] = parse_mixed_datetime(hours[column])
    return active, hours


# ---------- Monthly processing ----------
def prev_month_range(reference_date=None):
    reference_date = reference_date or business_now()
    reference_date = reference_date.replace(hour=0, minute=0, second=0, microsecond=0)
    first_of_this_month = reference_date.replace(day=1)
    end_last_month = first_of_this_month - timedelta(seconds=1)
    start_last_month = end_last_month.replace(day=1, hour=0, minute=0, second=0)
    return start_last_month, end_last_month


def generate_full_weeks_for_month(start_month, end_month):
    first_sunday = start_month - timedelta(days=(start_month.weekday() + 1) % 7)
    weeks = []
    current_start = first_sunday
    while current_start <= end_month:
        current_end = current_start + timedelta(days=6, hours=23, minutes=59, seconds=59)
        if current_end >= start_month:
            label = (
                f"{current_start.strftime('%Y-%m-%d')} "
                f"to {current_end.strftime('%Y-%m-%d')}"
            )
            weeks.append((current_start, current_end, label))
        current_start += timedelta(days=7)
    return weeks


def process_month(active, hours, start_month, end_month):
    active = active.copy()
    hours = hours.copy()
    active_emails = set(active["Trainee Email"].dropna())

    trainee_info = {}
    violations_map = {}
    resq_map = {}
    missing_weeks_map = {}

    for _, row in active.iterrows():
        email = row.get("Trainee Email")
        if pd.isna(email):
            continue
        trainee_info[email] = {
            "Trainee First Name": row.get("Trainee First Name"),
            "Trainee Last Name": row.get("Trainee Last Name"),
            "Program": row.get("Program"),
            "Program Admin Email": row.get("Program Admin Email"),
        }

    for week_start, week_end, week_label in generate_full_weeks_for_month(start_month, end_month):
        hours_week = hours.loc[
            (hours["Actual Start"] >= week_start)
            & (hours["Actual Start"] <= week_end)
        ].copy()

        target_month_mask = hours_week["Actual Start"].between(
            start_month, end_month, inclusive="both"
        )
        resq_entries = hours_week[
            hours_week["Work Type"].str.contains("ResQ", na=False, case=False)
            & target_month_mask
        ]
        for _, row in resq_entries.iterrows():
            email = row.get("Trainee Email")
            if pd.notna(email):
                resq_map[email] = True

        violation_flag = (
            hours_week["In Violation"].astype("string").str.strip().str.lower()
        ).isin(["yes", "y"])
        violation_entries = hours_week.loc[violation_flag & target_month_mask]
        for _, row in violation_entries.iterrows():
            email = row.get("Trainee Email")
            if pd.isna(email):
                continue
            start_text = row["Actual Start"].strftime("%m/%d/%Y")
            message = f"{start_text} {row.get('Rules Violated', '')}".strip()
            violations_map.setdefault(email, set()).add(message)

        emails_this_week = set(hours_week["Trainee Email"].dropna())
        for email in active_emails - emails_this_week:
            missing_weeks_map.setdefault(email, set()).add(week_label)

        if not hours_week.empty:
            def expand_shift_days(row):
                start, end = row["Actual Start"], row["Actual End"]
                if pd.isna(start) or pd.isna(end):
                    return []
                if end.date() < start.date():
                    return [start.date()]
                return list(pd.date_range(start.date(), end.date()).date)

            hours_week["Days Covered"] = hours_week.apply(expand_shift_days, axis=1)
            days_worked = (
                hours_week.explode("Days Covered")
                .groupby("Trainee Email")["Days Covered"]
                .nunique()
            )
            for email in days_worked[days_worked < 4].index:
                missing_weeks_map.setdefault(email, set()).add(week_label)

    all_emails = (
        set(violations_map) | set(resq_map) | set(missing_weeks_map)
    )
    rows = []
    for email in sorted(email for email in all_emails if pd.notna(email)):
        info = trainee_info.get(email, {})
        rows.append({
            "Trainee Email": email,
            "Trainee First Name": info.get("Trainee First Name"),
            "Trainee Last Name": info.get("Trainee Last Name"),
            "Program": info.get("Program"),
            "Program Admin Email": info.get("Program Admin Email"),
            "ResQ Violations": "Yes" if resq_map.get(email) else np.nan,
            "Violations": ", ".join(sorted(violations_map.get(email, []))) or np.nan,
            "Week(s) of Missing Hours": (
                ", ".join(sorted(missing_weeks_map.get(email, []))) or np.nan
            ),
        })

    consolidated = pd.DataFrame(rows, columns=OUTPUT_COLUMNS)
    if PILOT_ONLY:
        consolidated = consolidated[consolidated["Program"].isin(PILOTS)]
    return consolidated


# ---------- Program contacts and output ----------
def split_contact_name(value):
    if pd.isna(value):
        return pd.Series([pd.NA, pd.NA])
    value = str(value).strip()
    if "," in value:
        last, first = value.split(",", 1)
        return pd.Series([first.strip(), last.strip()])
    parts = value.split(maxsplit=1)
    return pd.Series([parts[0], parts[1] if len(parts) > 1 else pd.NA])


def build_program_info(active):
    program_info = active[[
        "Program", "Person's Program Director", "Program Director Email",
        "Person's Program Coordinator", "Program Admin Email",
    ]].copy()
    program_info[["Program Director First Name", "Program Director Last Name"]] = (
        program_info["Person's Program Director"].apply(split_contact_name)
    )
    program_info[["Program Admin First Name", "Program Admin Last Name"]] = (
        program_info["Person's Program Coordinator"].apply(split_contact_name)
    )
    return (
        program_info[[
            "Program", "Program Director First Name", "Program Director Last Name",
            "Program Director Email", "Program Admin First Name",
            "Program Admin Last Name", "Program Admin Email",
        ]]
        .dropna(subset=["Program"])
        .drop_duplicates(subset=["Program"])
    )


def add_excel_table(worksheet, dataframe, table_name):
    rows = max(dataframe.shape[0] + 1, 1)
    columns = max(dataframe.shape[1], 1)
    table = Table(
        displayName=table_name,
        ref=f"A1:{get_column_letter(columns)}{rows}",
    )
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True
    )
    worksheet.add_table(table)


def save_output(consolidated_df, start_month, program_counts_df):
    output_name = f"{OUTPUT_PREFIX}_{start_month.strftime('%m_%Y')}.xlsx"
    output_path = os.path.join(folder_path, output_name)

    qc_df = consolidated_df.groupby("Program").size().reset_index(name="Count")
    qc_df["SummaryLine"] = (
        qc_df["Program"] + " → " + qc_df["Count"].astype(str) + " trainees"
    )
    summary_df = pd.DataFrame({"FullSummary": ["\n".join(qc_df["SummaryLine"])]})

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        consolidated_df.to_excel(writer, sheet_name="Sheet1", index=False)
        summary_df.to_excel(writer, sheet_name="Sheet2", index=False)
        program_counts_df.to_excel(writer, sheet_name="Program Counts", index=False)

    workbook = load_workbook(output_path)
    add_excel_table(workbook["Sheet1"], consolidated_df, "Table1")
    add_excel_table(workbook["Sheet2"], summary_df, "Table2")
    add_excel_table(workbook["Program Counts"], program_counts_df, "Table3")
    workbook.save(output_path)
    workbook.close()
    del workbook
    gc.collect()
    logging.info("Saved output to %s", output_path)
    return output_path


# ---------- Main ----------
def main():
    logging.info("Starting monthly compliance processing...")
    ensure_dirs()
    active, hours, active_file, hours_file = read_inputs()
    active, hours = normalize_and_clean(active, hours)

    start_month, end_month = prev_month_range()
    logging.info("Analyzing previous month: %s -> %s", start_month, end_month)
    consolidated_df = process_month(active, hours, start_month, end_month)

    program_info = build_program_info(active)
    consolidated_df["Program_clean"] = (
        consolidated_df["Program"].astype("string").str.strip().str.lower()
    )
    program_info["Program_clean"] = (
        program_info["Program"].astype("string").str.strip().str.lower()
    )
    consolidated_df = consolidated_df.merge(
        program_info,
        on="Program_clean",
        how="left",
        suffixes=("", "_info"),
        validate="many_to_one",
    ).drop(columns="Program_clean")

    program_counts_df = (
        consolidated_df.groupby("Program", dropna=False)
        .size()
        .reset_index(name="Count")
    )
    program_counts_df["Program_clean"] = (
        program_counts_df["Program"].astype("string").str.strip().str.lower()
    )
    program_counts_df = program_counts_df.merge(
        program_info,
        on="Program_clean",
        how="left",
        suffixes=("", "_info"),
        validate="many_to_one",
    ).drop(columns="Program_clean")

    save_output(consolidated_df, start_month, program_counts_df)
    logging.info("Processing complete.")


if __name__ == "__main__":
    main()
