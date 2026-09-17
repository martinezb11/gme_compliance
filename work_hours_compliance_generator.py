import os
import sys
import shutil
import logging
import warnings
import time
import gc
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

pd.set_option('future.no_silent_downcasting', True)
warnings.simplefilter(action='ignore', category=FutureWarning)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_FILE = os.path.join(SCRIPT_DIR, 'gme_weekly_compliance.log')

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler()
    ]
)

class LoggerWriter:
    def __init__(self, level):
        self.level = level

    def write(self, message):
        if message.strip():
            self.level(message)

    def flush(self):
        pass

sys.stdout = LoggerWriter(logging.info)
sys.stderr = LoggerWriter(logging.error)


def fail(message):
    """Print a teammate-friendly error and exit with a nonzero status."""
    print("")
    print("============================================================")
    print("FAILED - Weekly Compliance file was NOT created")
    print(message)
    print("No emails should be sent from Power Automate.")
    print(f"Technical log: {LOG_FILE}")
    print("============================================================")
    raise SystemExit(1)


def handle_unexpected_exception(exc_type, exc_value, exc_traceback):
    """Log unexpected processing errors and leave a simple message on screen."""
    if issubclass(exc_type, KeyboardInterrupt):
        sys.__excepthook__(exc_type, exc_value, exc_traceback)
        return

    logging.error(
        "Unexpected error while generating the weekly compliance file.",
        exc_info=(exc_type, exc_value, exc_traceback),
    )
    print("")
    print("============================================================")
    print("FAILED - Weekly Compliance file was NOT created")
    print("An unexpected processing error occurred.")
    print("The source files were left in place whenever possible.")
    print("Do not run the Power Automate email flow.")
    print(f"Technical log: {LOG_FILE}")
    print("============================================================")


sys.excepthook = handle_unexpected_exception


print("============================================================")
print("GME WEEKLY COMPLIANCE")
print("============================================================")
print("Checking setup and required files...")

folder_path = os.environ.get('FOLDER_PATH_gme_compliance', '').strip().strip('"')
if not folder_path:
    fail("The shared GME folder has not been configured. Run the batch file and complete the one-time folder setup.")

folder_path = os.path.abspath(os.path.expandvars(os.path.expanduser(folder_path)))
if not os.path.isdir(folder_path):
    fail(f"The configured GME folder could not be found:\n{folder_path}\nRun the batch file again and enter the correct shared-folder path.")

old_file_folder_path = os.path.join(folder_path, 'past_lists')
old_active_file_path = os.path.join(old_file_folder_path, 'old_active_list')
old_hours_file_path = os.path.join(old_file_folder_path, 'old_hours_list')
old_compliance_file_path = os.path.join(old_file_folder_path, 'old_compliance_list')

for archive_folder in (old_active_file_path, old_hours_file_path, old_compliance_file_path):
    os.makedirs(archive_folder, exist_ok=True)

active_file_name = 'active.xlsx'
hours_file_name = 'hours.xlsx'
pd_list_file_name = 'PA and PD listing July 2026.xlsx'

active_file_path = os.path.join(folder_path, active_file_name)
hours_file_path = os.path.join(folder_path, hours_file_name)
pd_list_file_path = os.path.join(folder_path, pd_list_file_name)

required_files = [active_file_path, hours_file_path, pd_list_file_path]
missing_files = [os.path.basename(path) for path in required_files if not os.path.isfile(path)]
if missing_files:
    fail(
        "Missing required file(s): " + ", ".join(missing_files) +
        f"\nPlace the required file(s) in:\n{folder_path}"
    )

for path in required_files:
    print(f"[OK] {os.path.basename(path)}")

# Remove an abandoned temporary output from a previously interrupted run.
temp_output = os.path.join(folder_path, 'weekly_compliance_email_list_NEW.xlsx')
if os.path.exists(temp_output):
    try:
        os.remove(temp_output)
    except OSError as exc:
        fail(f"A temporary output file is open or locked:\n{temp_output}\nClose Excel and try again.\nDetails: {exc}")

try:
    active = pd.read_excel(active_file_path)
    hours = pd.read_excel(hours_file_path)
    pd_list = pd.read_excel(pd_list_file_path)
except PermissionError:
    fail("One of the required Excel files is open or locked. Close the Excel files and run the batch file again.")
except Exception as exc:
    fail(f"The required Excel files could not be read. Confirm they are valid Excel exports and try again.\nDetails: {exc}")

print("Required files loaded successfully.")
print("Processing last week's compliance data...")

hours[['Trainee Last Name', 'Trainee First Name']] = hours['Person'].str.split(',', n=1, expand=True)

# Remove any leading/trailing spaces
hours['Trainee Last Name'] = hours['Trainee Last Name'].str.strip()
hours['Trainee First Name'] = hours['Trainee First Name'].str.strip()
#rename columns 

hours_columns = ["Person's National Provider Identifier", 'Person', 'Status', 'Program',
       'Work Type', 'Start Date/Time', 'End Date/Time', 'Hours Worked',
       'Rotation', 'Rotation Start Date', 'Rotation End Date', 'Source',
       'Resident Approved', 'Administrator Approved', 'Institution/Location',
       'In Violation', 'Violations', 'Rules Violated', 'Comment', 'Comment By',
       'Last Update', 'Date Logged', "Person's Coordinator Email",
       "Person's Primary E-Mail Address", "Person's Program Coordinator",
       "Person's Program Director", 'Trainee Last Name', 'Trainee First Name']

active_columns = ['ID Number', 'Last Name', 'First Name', 'Middle Name',
       "Person's National Provider Identifier",
       "Person's Primary E-Mail Address", 'Department/Division', 'Program',
       "Person's Program Director", 'Status', "Person's Program Start Date",
       "Person's Program End Date", "Person's Coordinator Email",
       "Person's Program Coordinator"]

#build list for email automation
table_list_columns = ["Trainee First Name", "Trainee Last Name", "Trainee Email", "Date of Missing Hours", "Week of Missing Hours", "Violations", "ResQ Violations",
                     "Program Admin First Name",	"Program Admin Last Name", "Program Admin Email", "Program Director First Name", "Program Director Last Name", "Program Director Email",
                     "80 Hr", "Day Off", "Call", "24+", "SB"]

hours_column_update = ["Person's National Provider Identifier", 'Person', 'Status', 'Program',
       'Work Type', 'Actual Start', 'Actual End', 'Actual Hours Worked', 
       'Rotation', 'Rotation Start Date', 'Rotation End Date', 'Source', 
       'Resident Approved', 'Administrator Approved', 'Institution/Location', 
       'In Violation', 'Violation(s)', 'Rules Violated', 'Comment', 'Comment By',
       'Last Update', "Date Logged", "Program Admin Email", 
       "Trainee Email", "Person's Program Coordinator", 
       "Person's Program Director", 'Trainee Last Name', 'Trainee First Name',]

active_columns_update = ['ID Number', 'Trainee Last Name', 'Trainee First Name', 'Middle Name',
       "Person's National Provider Identifier",
       "Trainee Email", 'Department/Division', 'Program',
       "Person's Program Director", 'Status', "Person's Program Start Date",
       "Person's Program End Date", "Program Admin Email",
       "Person's Program Coordinator"]


#update column names
hours.columns = hours_column_update
active.columns = active_columns_update

hours['Trainee Email'] = hours['Trainee Email'].str.lower()
active['Trainee Email'] = active['Trainee Email'].str.lower()

hours['Program Admin Email'] = hours['Program Admin Email'].str.lower()
active['Program Admin Email'] = active['Program Admin Email'].str.lower()

pd_list['programcoordinatoremail'] = pd_list['programcoordinatoremail'].str.lower()
active = active[active['Status']!='Chief Resident']
pd_list_columns = ['program', 'department', 'programdirector','programdirector_first_name',
       'programdirector_last_name', 'programdirectoremail',
       'programcoordinator', 'programcoordinatoremail']

pd_list_columns_update = ['Program', 'department', 'Program Director', 'Program Director First Name',
       'Program Director Last Name', 'Program Director Email',
       'programcoordinator', 'Program Admin Email']
pd_list.columns = pd_list_columns_update
# filter down hours based on week of interest
# define week of interest

# Get today's date (midnight)
today = datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)

# Determine most recent Sunday (start of the current week)
# weekday(): Monday=0, Sunday=6 → days_since_sunday = (weekday + 1) % 7
days_since_sunday = (today.weekday() + 1) % 7
start_of_this_week = today - timedelta(days=days_since_sunday)

# Define last week's range (Sunday → next Saturday)
start_of_last_week = start_of_this_week - timedelta(days=7)
end_of_last_week = start_of_this_week - timedelta(days=1)   # Saturday

# Adjust times
start_of_last_week = start_of_last_week.replace(hour=0, minute=0, second=0, microsecond=0)  # Sunday 12:00 AM
end_of_last_week = end_of_last_week.replace(hour=23, minute=59, second=0, microsecond=0)      # Saturday 11:59 PM



#added for sftp files
hours['Actual End'] = pd.to_datetime(
    hours['Actual End'],
    format='%m/%d/%Y, %I:%M:%S %p',
    errors='coerce'
)

hours['Actual Start'] = pd.to_datetime(
    hours['Actual Start'],
    format='%m/%d/%Y, %I:%M:%S %p',
    errors='coerce'
)

mask = (
    (hours['Actual End'] >= start_of_last_week) &
    (hours['Actual Start'] <= end_of_last_week)
)

df_last_week = hours.loc[mask].copy()




# Filter rows between end and start of week
#mask = (hours['Actual End'] >= start_of_last_week) & (hours['Actual Start'] <= end_of_last_week)
#df_last_week = hours.loc[mask].copy() 

#use different week for resQ and violations, we don't need to check for cross over times
mask_non_hours = (hours['Actual Start'] >= start_of_last_week) & (hours['Actual Start'] <= end_of_last_week)
df_last_week_non_hours = hours.loc[mask_non_hours].copy() 


resQ = df_last_week_non_hours[df_last_week_non_hours['Work Type']=='ResQ Working']

df_last_week_non_hours['In Violation'] = df_last_week_non_hours['In Violation'].str.strip().str.lower()

valid_yes = ['yes', 'y']

violations = df_last_week_non_hours[df_last_week_non_hours['In Violation'].isin(valid_yes)]

#missing_hours
unique_emails_hours_entry = df_last_week["Trainee Email"].unique().tolist()

# Convert to set for faster lookup
email_set_hours = set(unique_emails_hours_entry)

# Get emails in df1 that are NOT in df2
emails_not_in_hours = set(active["Trainee Email"]) - email_set_hours

# Convert to a list if you want
emails_not_in_hours = list(emails_not_in_hours)

print(emails_not_in_hours)

violations['Violations'] = violations['Actual Start'].dt.strftime('%m/%d/%Y') +' '+ violations['Rules Violated']
# group by unique email
consolidated_violations = (
    violations.groupby(['Trainee Email'], as_index=False)
      .agg({
          'Trainee First Name': 'first',
          'Trainee Last Name': 'first',
          'Program Admin Email':'first',
          'Program':'first',
          'Violations': lambda x: ', '.join(sorted(set(x.dropna())))
      })
)
consolidated_resQ = (
    resQ.groupby(['Trainee Email'], as_index=False)
      .agg({
          'Trainee First Name': 'first',
          'Trainee Last Name': 'first',
          'Program Admin Email':'first',
          'Program':'first',
          'Work Type': lambda x: ', '.join(sorted(set(x.dropna())))
      })
)
consolidated_resQ['ResQ Violations'] = 'Yes'
consolidated_resQ = consolidated_resQ.drop('Work Type', axis=1)
# partial hour inclusion to the missing hours variable 

#get count of days each day has added hours, if that count is less than 5, they are considered missing hours
df_last_week['Shift Date'] = df_last_week['Actual Start'].dt.date
days_worked = (
    df_last_week.groupby('Trainee Email')['Actual Start']
      .nunique()   # count unique dates
      .reset_index(name='Days Worked')
)

less_than_4 = days_worked[days_worked['Days Worked'] < 4]

df_filtered = df_last_week[df_last_week['Trainee Email'].isin(less_than_4['Trainee Email'])]

df_filtered = df_filtered.drop(columns= 'Shift Date')

df_filtered_unique = df_filtered.drop_duplicates(subset='Trainee Email', keep='first')

def expand_shift_days(row):
    start = row['Actual Start'].normalize()
    end = row['Actual End'].normalize()

    # Generate daily date range
    return pd.date_range(start, end, freq='D').date

df_last_week['Days Covered'] = df_last_week.apply(expand_shift_days, axis=1)
df_days_all = df_last_week.explode('Days Covered')

#need to remove days that are being covered outside of week due to crossover shifts
df_days = df_days_all[df_days_all['Days Covered']>= start_of_last_week.date()]

days_worked = (
    df_days.groupby('Trainee Email')['Days Covered']
           .nunique()
           .reset_index(name='Days Worked')
)

less_than_4 = days_worked[days_worked['Days Worked'] < 4]

df_filtered = df_last_week[
    df_last_week['Trainee Email'].isin(less_than_4['Trainee Email'])
]

df_filtered_unique = df_filtered.drop_duplicates(
    subset='Trainee Email',
    keep='first'
)

consolidated_partial_hours_miss = (
    df_filtered_unique.groupby(['Trainee Email'], as_index=False)
      .agg({
          'Trainee First Name': 'first',
          'Trainee Last Name': 'first',
          'Program':'first',
          'Program Admin Email':'first'
      })
)

consolidated_partial_hours_miss['Week of Missing Hours'] = start_of_last_week.strftime('%m/%d/%Y') +'-' + end_of_last_week.strftime('%m/%d/%Y')
#get hours together
hours_miss = active[active['Trainee Email'].isin(emails_not_in_hours)]
consolidated_hours_miss = (
    hours_miss.groupby(['Trainee Email'], as_index=False)
      .agg({
          'Trainee First Name': 'first',
          'Trainee Last Name': 'first',
          'Program':'first',
          'Program Admin Email':'first'
      })
)
consolidated_hours_miss['Week of Missing Hours'] = start_of_last_week.strftime('%m/%d/%Y') +'-' + end_of_last_week.strftime('%m/%d/%Y')
total_consolidated_hours_miss = pd.concat([consolidated_hours_miss,consolidated_partial_hours_miss], ignore_index= True)
total_consolidated_hours_miss_unique = total_consolidated_hours_miss.drop_duplicates(subset='Trainee Email', keep='first')
#join together 
table = pd.concat([consolidated_resQ, total_consolidated_hours_miss_unique, consolidated_violations], ignore_index= True)
id_cols = ['Trainee Email']

# All other columns to keep, filling NaNs where possible
value_cols = [col for col in table.columns if col not in id_cols]

# Group by email and take the first non-NaN for each column
consolidated_df = table.groupby(id_cols, as_index=False).agg(
    {col: 'first' for col in value_cols}
)
columns_to_use = ['Program Admin Email','Program Director First Name', 'Program Director Last Name', 'Program Director Email', 'Program']


consolidated_df1 = consolidated_df.merge(pd_list[columns_to_use], 
                                         on=["Program Admin Email","Program"], how="left")

# remove test cases from jeffrey.mckelvey@cshs.org	
consolidated_df1 = consolidated_df1[consolidated_df1['Trainee Email']!='jeffrey.mckelvey@cshs.org']
# Added filter for Pilot Programs
pilots = ['NEUROSURG-Neurological Surgery-ACGME', 'Imaging-Diagnostic Radiology-ACGME', 'MED-Pulmonary Disease & Critical Care Medicine-ACGME',
          'RAD-Radiation Oncology-ACGME', 'PEDS-Pediatric Medicine-ACGME', 'Surgery-Advanced GI MIS/Bariatric', 'MED-Hospice & Palliative Care Medicine-ACGME',
          'OB/GYN-Obstetrics & Gynecology-ACGME', 'MED-Rheumatology-ACGME', 'MED-Rheumatology-Research']
consolidated_df1 = consolidated_df1[consolidated_df1['Program'].isin(pilots)]



qc_df = (consolidated_df1
        .groupby('Program')
        .size()
        .reset_index(name='Count')
        )
qc_df['SummaryLine'] = qc_df['Program'] + ' → ' + qc_df['Count'].astype(str) + ' trainees'

# Convert 'SummaryLine' column into a single string with newline separators
full_summary = '\n'.join(qc_df['SummaryLine'].astype(str))

# Optionally, save it back to Excel in a new column or a single cell
# For example, create a new row with the concatenated summary
summary_df = pd.DataFrame({'FullSummary': [full_summary]})


compliance_list_name = 'weekly_compliance_email_list.xlsx'
compliance_list_location = os.path.join(folder_path, compliance_list_name)
temp_compliance_list_location = os.path.join(folder_path, 'weekly_compliance_email_list_NEW.xlsx')

# --- Save both DataFrames ---
with pd.ExcelWriter(temp_compliance_list_location, engine='openpyxl') as writer:
    consolidated_df1.to_excel(writer, sheet_name="Sheet1", index=False)
    summary_df.to_excel(writer, sheet_name="Sheet2", index=False)

# ensure writer handle released
try:
    del writer
except NameError:
    pass


# small pause to let OS release file lock
time.sleep(2)   # try 2 seconds; increase to 3-4 if still locked

# force garbage collection
gc.collect()

# --- Reopen workbook to add tables ---
wb = load_workbook(temp_compliance_list_location)

# --- Table for Sheet1 ---
ws1 = wb["Sheet1"]
num_rows1 = consolidated_df1.shape[0] + 1
num_cols1 = consolidated_df1.shape[1]
table_ref1 = f"A1:{chr(64 + num_cols1)}{num_rows1}"
tab1 = Table(displayName="Table1", ref=table_ref1)
style1 = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
tab1.tableStyleInfo = style1
ws1.add_table(tab1)

# --- Table for Sheet2 ---
ws2 = wb["Sheet2"]
num_rows2 = summary_df.shape[0] + 1
num_cols2 = summary_df.shape[1]
table_ref2 = f"A1:{chr(64 + num_cols2)}{num_rows2}"
tab2 = Table(displayName="Table2", ref=table_ref2)
style2 = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
tab2.tableStyleInfo = style2
ws2.add_table(tab2)

# --- Save ---
wb.save(temp_compliance_list_location)
wb.close()
del wb
gc.collect()
# Verify the completed temporary workbook before changing any source files.
if not os.path.exists(temp_compliance_list_location) or os.path.getsize(temp_compliance_list_location) == 0:
    raise RuntimeError("The compliance workbook was not created successfully. Source files were not archived.")

# Archive the previously published compliance workbook only after the new one is ready.
if os.path.exists(compliance_list_location):
    today_for_archive = datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)
    weekday = today_for_archive.weekday()
    if weekday == 0:      # Monday -> previous Thursday
        ref_date = today_for_archive - timedelta(days=4)
    elif weekday == 3:    # Thursday -> previous Monday
        ref_date = today_for_archive - timedelta(days=3)
    else:
        ref_date = today_for_archive

    old_output_name = f"weekly_compliance_email_list_{ref_date.strftime('%m_%d_%Y')}.xlsx"
    old_output_destination = os.path.join(old_compliance_file_path, old_output_name)

    # Avoid an overwrite error if a run is repeated on the same day.
    if os.path.exists(old_output_destination):
        timestamp = datetime.now().strftime('%H%M%S')
        old_output_destination = os.path.join(
            old_compliance_file_path,
            f"weekly_compliance_email_list_{ref_date.strftime('%m_%d_%Y')}_{timestamp}.xlsx"
        )

    shutil.move(compliance_list_location, old_output_destination)
    print(f"Archived previous compliance file: {os.path.basename(old_output_destination)}")

# Publish the verified workbook under the filename expected by Power Automate.
os.replace(temp_compliance_list_location, compliance_list_location)

# Archive this run's input files only after the final workbook has been published.
archive_date = datetime.today().strftime('%m_%d_%Y')
for source_path, archive_folder, base_filename in [
    (active_file_path, old_active_file_path, 'active.xlsx'),
    (hours_file_path, old_hours_file_path, 'hours.xlsx'),
]:
    base_name, ext = os.path.splitext(base_filename)
    archive_name = f"{base_name}_{archive_date}{ext}"
    archive_destination = os.path.join(archive_folder, archive_name)

    if os.path.exists(archive_destination):
        timestamp = datetime.now().strftime('%H%M%S')
        archive_name = f"{base_name}_{archive_date}_{timestamp}{ext}"
        archive_destination = os.path.join(archive_folder, archive_name)

    shutil.move(source_path, archive_destination)
    print(f"Archived input file: {archive_name}")

print("")
print("============================================================")
print("SUCCESS - Weekly Compliance file created")
print(f"Output: {compliance_list_location}")
print("You may now continue to the Power Automate flow.")
print("============================================================")
