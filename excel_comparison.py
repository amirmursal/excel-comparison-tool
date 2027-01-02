#!/usr/bin/env python3
"""
Excel File Comparison Tool
Compare Patient IDs between two Excel files and add insurance columns
"""

from flask import Flask, render_template_string, request, jsonify, send_file, redirect
import pandas as pd
import os
import io
from datetime import datetime, timedelta
from werkzeug.utils import secure_filename
import re
from numbers import Integral, Real
import imagen_row_form
from imagen_plan_build import plan_build_text

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16MB max file size

# Global variables to store session data
raw_data = None
previous_data = None
raw_filename = None
previous_filename = None
comparison_result = None

# Global variables for file merging (Comparison Tool)
merge_file1_data = None
merge_file2_data = None
merge_file1_filename = None
merge_file2_filename = None
merge_result = None

# Global variables for conversion report
conversion_data = None
conversion_filename = None
conversion_result = None

# Global variables for insurance name formatting
insurance_formatting_data = None
insurance_formatting_filename = None
insurance_formatting_result = None
insurance_formatting_output = ""

# Global variables for remarks update
remarks_appointments_data = None
remarks_excel_data = None
remarks_appointments_filename = None
remarks_remarks_filename = None
remarks_result = None
remarks_updated_count = 0

# Global variables for appointment report formatting
appointment_report_data = None
appointment_report_filename = None
appointment_report_result = None
appointment_report_output = ""

# Global variables for smart assist report formatting
smart_assist_data = None
smart_assist_filename = None
smart_assist_result = None
smart_assist_output = ""

# Global variables for consolidate report
consolidate_master_data = None
consolidate_daily_data = None
consolidate_master_filename = None
consolidate_daily_filename = None
consolidate_result = None
consolidate_output = ""

# Global variables for reallocation data generation
reallocation_consolidate_data = None
reallocation_blank_data = None
reallocation_consolidate_filename = None
reallocation_blank_filename = None
reallocation_result = None
reallocation_output = ""
reallocation_merged_data = None
reallocation_available_remarks = []
reallocation_available_agents = []
reallocation_selected_remarks = []
reallocation_selected_agents = []

# Global variables for general comparison
general_primary_data = None
general_main_data = None
general_primary_filename = None
general_main_filename = None
general_comparison_result = None
general_comparison_output = ""
general_comparison_updated_data = None

# Global variables for data cleanser
data_cleanser_data = None
data_cleanser_filename = None
data_cleanser_result = None
data_cleanser_output = ""
data_cleanser_processed_data = None

# Global variables for Remove Duplicate
remove_dup_data = None  # {sheet_name: df}
remove_dup_filename = None
remove_dup_result = None
remove_dup_output = ""
remove_dup_processed_data = None  # output workbook sheets

# Global variables for agent & remark transfer
agent_remark_transfer_data = None
agent_remark_transfer_filename = None
agent_remark_transfer_result = None
agent_remark_transfer_output = ""
agent_remark_transfer_processed_data = None

# Global variables for EV Allocation report (multi-file upload by filename)
ev_allocation_files = (
    {}
)  # filename -> {"data": {sheet_name: df}, "filename": original_filename}
ev_allocation_result = None
ev_allocation_output = None  # bytes for download when ready
ev_allocation_output_filename = ""

# Dental BV Report globals
dental_bv_step1_data = None  # DataFrame of combined Step 1 rows
dental_bv_step2_data = None  # DataFrame of combined Step 2 rows
dental_bv_step3_data = None  # DataFrame of combined Step 3 rows
dental_bv_step1_output = None  # bytes for step 1 download
dental_bv_step2_output = None  # bytes for step 2 download
dental_bv_step3_output = None  # bytes for step 3 download
dental_bv_result_step1 = None
dental_bv_result_step2 = None
dental_bv_result_step3 = None
dental_bv_final_output = None  # bytes for final combined download

# Agent Productivity Tracker globals
apt_data = None  # {sheet_name: df}
apt_filename = None
apt_selected_sheet = None
apt_sheet_columns = []  # column names from selected sheet
apt_agent_col = None  # user-selected agent/auditor column
apt_date_col = None  # user-selected date column
apt_remark_values = []  # unique remark values from selected sheet
apt_selected_remarks = []
apt_result = None
apt_output = None  # bytes for download

# NH Allocation Report globals
nh_data = None  # {sheet_name: df} from first file
nh_filename = None
nh_selected_sheet = None
nh_remark_values = []
nh_selected_remarks = []
nh_filtered_df = None  # DataFrame after excluding selected remarks
nh_step2_files = None  # list of {"filename": str, "sheets": {sheet_name: df}} after Step 2 upload, before sheet selection
nh_file2_data = None  # DataFrame from second file(s) after merge
nh_file2_filename = None
nh_result = None
nh_output = None  # bytes for download

# Master Allocation Builder globals
mab_step1_files = []  # list of {"filename": str, "sheets": {sheet_name: df}, "sheet_names": [str], "selected_sheet": str}
mab_result = None
mab_output = ""
mab_step1_selected_sheets = {}  # filename -> selected sheet name
mab_step1_unique_appointment_dates = []  # MM/DD/YYYY strings
mab_step1_excluded_appointment_dates = []
mab_step1_unique_remarks = []
mab_step1_excluded_remarks = []
mab_step1_work_done_data = None  # {"Work Done": df}
mab_step2_files = []  # list of {"filename": str, "sheets": {sheet_name: df}, "sheet_names": [str], "selected_sheet": str}
mab_step2_selected_sheets = {}  # filename -> selected sheet name
mab_step2_filter_by = "agent_name"
mab_step2_unique_filter_values = []
mab_step2_selected_filter_values = []
mab_step2_master_data = None  # {"Previous Allocation Master": df}
mab_step2_result = None
mab_step2_output = ""
mab_step3_comparison_file = None  # {"filename": str, "sheets": {sheet: df}, "sheet_names": [str], "selected_sheet": str}
mab_step3_result = None
mab_step3_output = ""
mab_step3_merged_data = None  # {"Step 3 Merged": df}
mab_step3_primary_sheet_name = None
mab_step4_result = None
mab_step4_output = ""
mab_step4_final_data = None  # {"Final Master Allocation": df}

# AirPay Report globals (4 labeled inputs → Process All)
airpay_result = None  # overall process status
airpay_step1_data = None  # {sheet_name: df} from AirPay appointments CSV
airpay_step1_filename = None
airpay_step1_result = None
airpay_step2_data = None  # Appointment Report formatted
airpay_step2_filename = None
airpay_step2_result = None
airpay_step3_data = None  # Conversion Report formatted
airpay_step3_filename = None
airpay_step3_result = None
airpay_step4_data = None  # Smart Assist Report formatted (filled from Step 2)
airpay_step4_filename = None
airpay_step4_result = None
airpay_eligible_data = None  # Step 1 with Remark updated from Step 4
# AirPay Step 5: Day + Night Shift Consolidated combine
airpay_step5_day_filename = None
airpay_step5_night_filename = None
airpay_step5_data = None  # {"Combined": df}
airpay_step5_result = None
# AirPay Step 6: IV Consolidate upload (stored for download via Process All)
airpay_step6_data = None  # {sheet_name: df}
airpay_step6_filename = None
airpay_step6_result = None
# AirPay Before Allocation (two GC passes; final replaces Step 8):
# Pass 1: Eligible Updated Remark × IV Consolidate
# Pass 2: Pass-1 result × Day/Night Combined
# Output workbook = all Eligible sheets; Updated Remark replaced by Pass-2 result
airpay_before_allocation_data = None  # {sheet_name: df} full Eligible-shaped workbook
airpay_before_allocation_result = None

AIRPAY_BEFORE_ALLOCATION_KEY_COLUMNS = [
    "(PMS) Patient ID",
    "(PMS) Payer",
]
AIRPAY_BEFORE_ALLOCATION_UPDATE_COLUMNS = [
    "Allocation Date",
    "Received Date",
    "Priority Status",
    "OON 20%",
    "Remark",
    "Status Code",
    "Missing Info AP",
    "PMS Update",
    "Comment",
    "Work Date",
    "Agent Name",
]
# Before Allocation: these Remarks stay on "Today"; all other Remarks go to "AV"
AIRPAY_BEFORE_ALLOCATION_TODAY_REMARKS = {
    "ntc",
    "ats",
    "ntbp",
    "workable",
    "pending",
}
# Today sheet: if (PMS) Payer matches (case-insensitive), set Remark = "NTC"
AIRPAY_BEFORE_ALLOCATION_NTC_PAYERS = {
    "90 degree benefits oklahoma",
    "adventist risk management",
    "afscme",
    "benefit administration services",
    "benefit plan administrators",
    "benefit programs administration",
    "best life",
    "careington benefit solutions",
    "central states(dos",
    "coastal administrative services",
    "companion life",
    "core health benefits",
    "dental care plus",
    "devoted health",
    "employer driven insurance services (e.d.i.s",
    "formula benefits corporation",
    "health net insurance",
    "healthchoice",
    "henner gmc",
    "kaiser permanente",
    "kansas city",
    "key benefit adminstrators",
    "kleer plan",
    "mayo clinic direct reimbursement plan",
    "mayo health plan",
    "national elevator industry",
    "pacific life dental",
    "pacificsource health plans",
    "pacificsource-waiting periods",
    "personify health",
    "plan administrators inc.-kaiser permanente",
    "prairie states enterprises, inc",
    "professional benefit administrators",
    "providence health plan",
    "qtc",
    "seafarers claims department",
    "sisco",
    "southland dental benefit solutions",
    "the dental shop",
    "trust dental plan",
    "web tpa",
    "wellcare health plans",
    "wellness plan",
    "zenith administrators",
}
# Today sheet: if (PMS) Payer matches, set Remark = "FAX"
# (skip when Remark is already NTC or NTBP)
AIRPAY_BEFORE_ALLOCATION_FAX_PAYERS = {
    "meritain",
    "truassure",
    "physician mutual",
    "unum",
    "always care",
    "colonial",
}
AIRPAY_BEFORE_ALLOCATION_FAX_SKIP_REMARKS = {
    "ntc",
    "ntbp",
}
# Today sheet: if (PMS) Payer matches, set Remark = "Skygen"
AIRPAY_BEFORE_ALLOCATION_SKYGEN_PAYERS = {
    "moonlight graham",
    "dentaquest",
    "bcbs mi",
    "network health wisconsin",
    "aflac",
    "dd ky",
    "uhc community plan ( medicare)",
}

# Eligible final download: preferred column order; extras appended after these.
AIRPAY_ELIGIBLE_OUTPUT_COLUMNS = [
    "Allocation Date",
    "Received Date",
    "Appointment Date",
    "Carrier Phone",
    "(PMS) Plan ID",
    "Insurance Type",
    "Subscriber Name",
    "Subscriber DOB",
    "Patient Name",
    "Patient DOB",
    "Status",
    "Provider Name",
    "Location",
    "(PMS) Subscriber ID",
    "Priority Status",
    "OON 20%",
    "(PMS) Patient ID",
    "(PMS) Payer",
    "Airpay Estimate",
    "Remark",
    "Status Code",
    "Missing Info AP",
    "PMS Update",
    "Comment",
    "Work Date",
    "Agent Name",
    "Supervisor",
    "Auditor",
    "QC Agent",
    "QC Status",
    "QC Comments",
    "QC Date",
    "Agent 1",
    "Remark 1",
]

# Eligible final: Location values → "Location Not to Work".
# Match case-insensitively only; do not alter commas, spaces, or dots.
AIRPAY_NOT_TO_WORK_LOCATIONS = {
    "aesthetica contemporary dentistry",
    "alaniz dental group",
    "bayshore dental",
    "brennan dental",
    "bruce mitchell family dentistry",
    "connor family dentistry",
    "denmark dentistry",
    "elements dental",
    "fiedler dentistry",
    "harmony dental",
    "hart family dentistry",
    "hastings dental",
    "koopah & koopah",
    "kurt r k kwiatkowski, dds",
    "kurt r. kwiatkowski, dds",
    "kurt r kwiatkowski, dds",
    "laguna family dentistry",
    "maple city dentistry",
    "medical center dental",
    "nathan j wong",
    "nathan j wong dds inc.",
    "otteson family and cosmetic dentistry",
    "sandcrest dental health",
    "smile crafters",
    "smiles on clark",
    "stickney dental",
    "toothologie",
    "toothologie - a smile studio",
}


def _airpay_location_match_key(val):
    """Case-insensitive Location key; preserves commas, spaces, and dots as-is."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (ValueError, TypeError):
        pass
    s = str(val).strip().lower()
    if not s or s == "nan":
        return ""
    return s


AIRPAY_NOT_TO_WORK_LOCATION_KEYS = {
    _airpay_location_match_key(name) for name in AIRPAY_NOT_TO_WORK_LOCATIONS
}
AIRPAY_NOT_TO_WORK_LOCATION_KEYS.discard("")

# Eligible final: Updated Remark Location values → set OON 20% = "YES"
# (case-insensitive exact match; do not alter commas, spaces, or dots).
AIRPAY_OON_20_YES_LOCATIONS = {
    "alaniz dental group",
    "bruce mitchell family dentistry",
    "desert ridge prosthodontics",
    "door county dental care",
    "drs. browning, pafford, and flores",
    "nathan j wong dds inc.",
    "o'bryan advanced dentistry",
    "otteson family and cosmetic dentistry",
    "preferred dental partners - beaver dam",
    "preferred dental partners - horicon",
}
AIRPAY_OON_20_YES_LOCATION_KEYS = {
    _airpay_location_match_key(name) for name in AIRPAY_OON_20_YES_LOCATIONS
}
AIRPAY_OON_20_YES_LOCATION_KEYS.discard("")

# Eligible final: (PMS) Payer values → "Insurance Not to Work" (case-insensitive).
AIRPAY_NOT_TO_WORK_PAYERS = {
    "affordable dental plan",
    "cash pt",
    "community dental associates",
    "heiden dental plan",
    "in house discount plan",
    "loyalties member",
    "membership plan august 2024",
    "optimal health club plan",
    "*optimal health club plan",
    "plan for health",
}

NH_OUTPUT_COLUMNS = [
    "Software",
    "Office Name",
    "Dr. Name",
    "PracticeId",
    "Location",
    "Source",
    "Received Date",
    "Appointment",
    "Patient Name",
    "DOS/DOB",
    "Patient ID",
    "Insurance",
    "Policy ID",
    "Tel",
    "Status Code",
    "Comment",
    "Rep",
    "Agent Name",
    "Remark",
    "Work Date",
    "Subscriber Name",
    "Subscriber DOB",
    "State",
    "Time Zone",
    "Contract Start",
    "Next Appointment Date",
    "Status",
    "QC Agent",
    "QC Comments",
    "Date work",
]

# Final NH Allocation output: format these as MM/DD/YYYY when parseable; else keep value as-is.
NH_DATE_COLUMNS_MM_DD_YYYY = [
    "Received Date",
    "DOS/DOB",
    "DOB",
    "Work Date",
    "Subscriber DOB",
    "Date work",
    "Appointment",
]

NH_COLUMN_ALIASES = {
    "Appointment": ["Appointmen", "Appointment Date"],
    "Software": ["System"],
    "Office Name": ["Office"],
    "PracticeId": ["Practice ID"],
    "Agent Name": ["Agent"],
    "Dr. Name": ["Doctor Name", "Dr Name", "Doctor", "Dr."],
}

NH_STEP1_COLUMN_MAPPING = {
    "System": "Software",
    "Office": "Office Name",
    "Appointment Date": "Appointment",
    "Appoinment Date": "Appointment",
    "Appointmen": "Appointment",
    "Appointment": "Appointment",
    "Practice ID": "PracticeId",
    "Dr. Name": "Dr. Name",
    "Doctor Name": "Dr. Name",
    "Dr Name": "Dr. Name",
    "Doctor": "Dr. Name",
}

# Insurance values that should set Remark to "Not to Work" in NH final output (matched case-insensitively)
NH_INSURANCE_NOT_TO_WORK = {
    "anthem medicaid",
    "caresource",
    "delta dental ins company mc",
    "dentaquest",
    "molina",
    "molina healthcare",
    "nh medicaid",
    "scion",
    "husky",
    "buckeye medicaid",
    "dentical",
    "masshealth",
    "mcna",
}

# NH: Office name starts with "NADG" + these exact insurances (case-insensitive) -> Remark "Not to Work"
NH_NADG_SPECIAL_NOT_TO_WORK_INSURANCE = frozenset(
    {
        "envolve dental oh claims",
        "mcna dental (fl medicaid)",
    }
)

DENTAL_BV_OUTPUT_COLUMNS = [
    "Software",
    "Office Name",
    "Practice ID",
    "Location",
    "Doctor Name",
    "Department",
    "Source",
    "Received date",
    "Appointment",
    "Patient Name",
    "DOB",
    "Patient ID",
    "Insurance",
    "Policy ID",
    "Phone",
    "Status",
    "Comments",
    "Fee Schedule",
    "Rep",
    "Agent",
    "Remark",
    "Work Date",
    "Subscriber Name",
    "Subscriber DOB",
    "Zip Code",
    "Group#",
    "QC Agent",
    "QC Comments",
    "Date work",
    "Pop Up",
    "Fa Note",
]


def _dental_bv_norm_col_key(name):
    """Normalize a column header for Dental BV alias matching (spaces/underscores/hyphens)."""
    return re.sub(r"[\s_\-]+", "", str(name).strip().lower())


# Incoming headers like "Group No" map to output column "Group#".
DENTAL_BV_OUTPUT_COL_ALIASES = {
    "groupno": "Group#",
}

# Final Dental BV Report: drop rows whose Insurance matches any of these (case-insensitive, trimmed).
DENTAL_BV_EXCLUDE_INSURANCE_RAW = (
    "DentaQuest - LA Medicaid Claims",
    "DentaQuest NM",
    "Indian Health Service (AHCCCS)",
    "Liberty Dental Plan (Medicaid)",
    "Maryland Healthy Smiles",
    "Maryland Healthy Smiles (Scion)",
    "Maryland Healthy Smiles/DDS Of MD",
    "MCNA",
    "MCNA ",
    "Scion (WV) Unicare,Aenta BH, Health plan, Chip",
    "Grand Total",
    "ACS",
    "Scion ",
)

DENTAL_BV_EXCLUDE_INSURANCE_NORMALIZED = frozenset(
    s.strip().lower() for s in DENTAL_BV_EXCLUDE_INSURANCE_RAW if s and s.strip()
)

# Dental BV Step 1: allowed filename patterns
DENTAL_BV_STEP1_FILE_RULES = [
    {"contains": "Stovall", "sheet": "Today"},
    {"contains": "Suri", "sheet": "Sheet1"},
    {"contains": "Orandi", "sheet": "Sheet1"},
]

# Dental BV Step 2: allowed filename patterns (order matters — "Previous Day" checked before "Today")
DENTAL_BV_STEP2_FILE_RULES = [
    {"contains": "Previous Day", "role": "previous"},
    {"contains": "Yesterday", "role": "yesterday"},
    {"contains": "Today", "role": "today"},
]

DENTAL_BV_STEP2_COMPARE_COLUMNS = [
    "Entity Code",
    "Pats Number",
    "Patient Name",
    "Carrier Name",
    "Insurer ID",
]

DENTAL_BV_STEP2_COLUMN_MAPPING = {
    "Entity Code": "Office Name",
    "Pats Number": "Patient ID",
    "Patient Name": "Patient Name",
    "Pats Birth Date": "DOB",
    "Next Appt": "Appointment",
    "Carrier Name": "Insurance",
    "Carrier Phone": "Phone",
    "Insurer ID": "Policy ID",
}

# Dental BV Step 3: allowed filename patterns
DENTAL_BV_STEP3_FILE_RULES = [
    # Raw Smilelink: use first worksheet in the workbook (name does not matter).
    {"contains": "Raw Smilelink", "role": "raw", "sheet": None},
    {"contains": "Consolidated", "role": "consolidated", "sheet": None},
]

DENTAL_BV_STEP3_MATCH_COLUMNS = ["Patient Name", "Insurance", "Policy ID"]

# Column mapping from Raw Smilelink input columns to output columns
DENTAL_BV_STEP3_COLUMN_MAPPING = {
    "Entity Code": "Office Name",
    "PatsLastname": "Patient Name",
    "PatsFirstname": "Patient Name",
    "Pats Last Name": "Patient Name",
    "Pats First Name": "Patient Name",
    "Pats Birth Date": "DOB",
    "PatsDOB": "DOB",
    "Future Appt": "Appointment",
    "Next Appt": "Appointment",
    "Carrier Name": "Insurance",
    "Carrier Phone": "Phone",
    "Pol Employee SSN ID": "Policy ID",
    "Insurer ID": "Policy ID",
    "Employee Birth Date": "Subscriber DOB",
    "Emp name last, First Need to merge": "Subscriber Name",
}

# EV Allocation: fixed output column order (you will map each input file's columns to these).
# "Reference" is still set per row for Department/Practice ID lookup and "Not to work" routing but is not exported.
EV_ALLOCATION_OUTPUT_COLUMNS = [
    "Software",
    "Office/Doctor Name",
    "Practice ID",
    "Location/EntityCode",
    "Department",
    "Source",
    "Received Date",
    "Appointment",
    "Patients Name",
    "DOB",
    "Patient ID/Chart#",
    "Insurance",
    "Policy ID",
    "Carrier Phone",
    "Status",
    "Comments",
    "Subscriber Name",
    "Subscriber DOB",
    "Rep",
    "Remark",
    "Work Date",
    "QC Agent",
    "QC Comments",
    "QC Date Work",
    "Agent 1",
]

# File identification: if filename contains this string -> use this format_key for column mapping.
EV_ALLOCATION_FILENAME_RULES = [
    {"contains": "Erickson", "format_key": "erickson"},
    {"contains": "Viva Smiles", "format_key": "hoang_viva_smiles"},
    {"contains": "Ismiles", "format_key": "hoang_ismiles"},
    {"contains": "Kates", "format_key": "kates"},
    {"contains": "Montefiore", "format_key": "montefiore"},
    {"contains": "ortho", "format_key": "ortho"},
    {"contains": "Raw SL Two Days", "format_key": "sl_evening"},
    {"contains": "SL Two Days", "format_key": "sl_evening"},
    {"contains": "SL Evening", "format_key": "sl_evening"},
    {"contains": "SL_Evening", "format_key": "sl_evening"},
    {"contains": "Raw SL Same Day", "format_key": "sl_medicaid"},
    {"contains": "SL Same Day", "format_key": "sl_medicaid"},
    {"contains": "Raw SL medicaid EV Morning", "format_key": "sl_medicaid"},
    {"contains": "SL medicaid", "format_key": "sl_medicaid"},
    {"contains": "SL_medicaid", "format_key": "sl_medicaid"},
]

# MCD insurance list: Reference = "MCD" when insurance name is in this set (case-insensitive). Used across all file formats.
EV_ALLOCATION_MCD_INSURANCE_LIST = frozenset(
    s.strip().lower()
    for s in [
        "Ameri health",
        "Amerihealth Caritas",
        "Care source",
        "Caresource medicaid",
        "Humana Healthy",
        "Humana healthy horizons-medicaid",
        "#Caresource",
        "*Ameri-Health Caritas",
        "*Anthem BCBS Medicaid",
        "*Caresource",
        "*Envolve-Buckeye",
        "*Humana Healthy Horizons",
        "*Molina",
        "*OH Medicaid and OH MyCare",
        "*United Healthcare Comm Plan",
        "ACS, Inc.",
        "AFFINITY BY MOLINA MEDICAID",
        "AFFINITY BY MOLINA MEDICAID CHP",
        "Amerihealth",
        "Amerihealth caritas Ohio",
        "Anthem",
        "ANTHEM-LIBERTY MEDICAID",
        "Buckeye",
        "Buckeye health",
        "Buckeye health plan",
        "Buckeye Medicaid",
        "Care souce Claims Dept",
        "Care source",
        "Caresouce Medicaid",
        "Caresource",
        "Caresource Claims",
        "Caresource medicaid",
        "CareSource MyCare Ohio",
        "Caresourse",
        "Delta Dental of Ohio (Medicaid Claims)",
        "DentaQuest - LA Medicaid Claims",
        "Dentaquest (sunlife company)",
        "DentaQuest CO",
        "DentaQuest NM",
        "DentaQuest of OH Claims",
        "DentaQuest/Medicaid",
        "DentaQuest-CHP/Medicaid",
        "DentaQuest-Molina/Medicaid",
        "DENTI-CAL",
        "DQ Emblem Health Medicaid",
        "DQ Emblem Health Medicaid CHP",
        "EMPIREBCBS HEALTHPLUS MEDICAID",
        "Envolve Dental OH Claims",
        "FIDELIS MEDICAID",
        "FIDELIS MEDICAID CHP",
        "HEALTHFIRST MEDICAID",
        "HEALTHFIRST MEDICAID CHP",
        "Healthplex",
        "HP Enterprises Claims",
        "Humana",
        "Humana health care",
        "Humana Healthy Horizon",
        "Humana Healthy Horizons",
        "HUSKY_Medicaid_CT_HP Enterprises-",
        "Indian Health Service (AHCCCS)",
        "Liberty",
        "Liberty (self bought) Plan",
        "Liberty Dental Claims",
        "Liberty Dental Plan",
        "Liberty Dental Plan (Medicaid)",
        "Libery Dental Plan",
        "Liberty Dental Plan/WV Medicaid",
        "Maryland Healthy Smiles",
        "Maryland Healthy Smiles (Scion)",
        "Maryland Healthy Smiles/DDS Of MD",
        "Maryland Healthy Smiles/Medicaid",
        "Mass Health Claims",
        "MassHealth Dental Claims",
        "MCNA",
        "MEDICAID NY DENTAL",
        "Medicaid/Medicaid",
        "METROPLUS MEDICAID",
        "METROPLUS MEDICAID CHP",
        "MHS",
        "Molina",
        "Molina (WV) Gainwell Technologies",
        "Molina Healhcare Claims",
        "molina healthcare",
        "Molina Healthcare Claims",
        "Molina/Medicaid",
        "MVP",
        "MVP CHP",
        "MVP MEDICAID",
        "OH Medicaid and OH MyCar",
        "OH Medicaid and OH MyCare",
        "Ohio Medicaid Claims",
        "Pending Medicaid",
        "Scion (WV) Unicare",
        "Aenta BH",
        "Health plan",
        "Chip",
        "Scion Ameri Health PA/Medicaid",
        "Scion/Medicaid",
        "UHC Emblem Health Medicaid",
        "UHC HIP Medicaid",
        "UHC HIP Medicaid CHP",
        "UHC MVP Medicaid",
        "UHC MVP Medicaid CHP",
        "United Healtcare Community Pla",
        "United health care community",
        "United Health Care Medicad part C",
        "United health careUnited healthcare",
        "United Healthcare Comm Plan",
        "United Healthcare Community Plan",
        "UnitedHealthcare Dental Claims",
        "UNITEDHEALTHCARE MEDICAID",
        "VA Smiles for Children",
        "VA Smiles For Children/Medicaid",
        "WV Chip Blue - Molina/Medicaid Blue Plan",
        "zzDentaQuest/Medicaid",
        "DentaQuest",
        "sooner care",
        "Paramount Advantage",
        "*Paramount Advantage",
    ]
)

# Commercial insurance list: Reference = "Commercial" when insurance name is in this set (case-insensitive). Used across all file formats.
EV_ALLOCATION_COMMERCIAL_INSURANCE_LIST = frozenset(
    s.strip().lower()
    for s in [
        "Aetna",
        "Aetna (Medical Address)",
        "Aetna *",
        "Aetna Dental",
        "Aetna HMO/DHMO",
        "Aetna PPO",
        "Aetna*",
        "Aetna* Fed VIP",
        "Alwayscare Dental",
        "Ameritas",
        "Ameritas (Lincoln, NE)",
        "Ameritas*",
        "Anthem BCBS",
        "Anthem BCBS (Empire)",
        "Anthem BCBS*",
        "ANTHEM DENTAL (NON PAR)",
        "Asbestos Workers ( Local 24 )",
        "BCBS",
        "BCBS FEP",
        "BCBS MA",
        "BCBS of Alabama",
        "BCBS of IL",
        "BCBS of Illinois",
        "BCBS Of LA Federal",
        "Bcbs Of MA",
        "BCBS of Minneapolis",
        "BCBS of MN",
        "BCBS of Oregon - Regence",
        "BCBS of Texas",
        "BCBS of TEXAS",
        "BCBS Of TX",
        "BEAM",
        "Bento",
        "Berkley County Board Of Education (UCR)",
        "Best Life Dental Ins",
        "BluCross BlueShield FEP BlueDental*",
        "Blue Cross Blue Sheild",
        "Blue Cross Blue Sheild of Massachusetts",
        "Blue Cross Blue Shield",
        "Blue Cross Blue Shield (Boston, MA)",
        "Blue Cross Blue Shield (Care First Blue Choice)",
        "Blue Cross Blue Shield (Care First)",
        "Blue Cross Blue Shield (Chattanooga, TN)",
        "Blue Cross Blue Shield (Dallas, TX)",
        "Blue Cross Blue Shield (FEP Blue Dental)",
        "Blue Cross Blue Shield (FEP Medical  Claims)",
        "Blue Cross Blue Shield (Medical Federal Claims)",
        "Blue Cross Blue Shield (Medical Plan ND50 Only)",
        "Blue Cross Blue Shield (Seattle, WA)",
        "Blue Cross Blue Shield Federal",
        "Blue Cross Blue Shield FEP",
        "Blue Cross Blue Shield of Louisiana",
        "Blue Cross Blue Shield of Texas",
        "Blue Cross Blue Shield of TN",
        "Blue Cross Blue Shields Of MA.",
        "Blue Cross Blue Shields of Texas",
        "BlueChoice Traditional Dental",
        "BlueCross BlueShield of Illinois",
        "BlueCross/BlueShield (FEP BlueDental)",
        "Care First*",
        "Carefirst Administrators",
        "CareFirst BCBS Mail Administrators",
        "CareFirst Blue Choice",
        "CareFirst BlueCross BlueShield",
        "Careington 500 Discount plan",
        "CF BCBS",
        "CF BCBS - INDIV SELECT*",
        "CF BCBS FEP*",
        "CF BCBS Mail Administrator*",
        "CF BCBS MD/REG*",
        "CF BCBS REG/TRAD *",
        "Cigna",
        "Cigna (HMO)",
        "Cigna (Loomis)",
        "Cigna Dental",
        "Cigna Dental (PPO)",
        "Cigna Dental (TPA)",
        "Cigna Health Care (PPO)",
        "Cigna International",
        "Cigna PPO",
        "Cigna PPO*",
        "Cigna*",
        "Companion Life",
        "Construction Workers Trust Fund",
        "Cresent Dental",
        "Delt Dental of Washington",
        "Delta Care USA-HMO",
        "Delta Dental",
        "Delta Dental  GA",
        "Delta Dental (Alpharetta, GA)",
        "Delta Dental (Boston, MA)",
        "Delta Dental (CA- Federal Services)",
        "Delta Dental (CA-Federal Services)",
        "Delta Dental (Concord, NH)",
        "Delta Dental (Farmington, MI)",
        "Delta Dental (Lisle, IL)",
        "Delta Dental (Little Rock, AR)",
        "Delta Dental (Louisville, KY)",
        "Delta Dental (Massachusetts Claims)",
        "Delta Dental (Mechanicsburg, PA)",
        "Delta Dental (Milwaukee,WI)",
        "Delta Dental (Minneapolis, MN)",
        "Delta Dental (Nebraska Claims)",
        "Delta Dental (New Jersey Claims)",
        "Delta Dental (Portland, OR)",
        "Delta Dental (Roanoke, VA)",
        "Delta Dental (Sacramento, CA)",
        "Delta Dental (Seattle, WA)",
        "Delta Dental (St. Louis, MO)",
        "Delta Dental (Stevens Point, WI)",
        "Delta Dental (Wichita, KS)",
        "Delta Dental *",
        "Delta Dental CA*",
        "Delta Dental CA* FED",
        "Delta Dental CO",
        "Delta Dental Federal Services",
        "Delta Dental GA*",
        "Delta Dental Idaho",
        "Delta Dental IL*",
        "Delta Dental Insurance Company",
        "Delta Dental MA*",
        "Delta Dental MI*",
        "Delta Dental MN",
        "Delta Dental MN / Wells fargo",
        "Delta Dental MO*",
        "Delta Dental NC",
        "Delta Dental NM",
        "Delta Dental NM DPO- Contracted Plan",
        "Delta Dental of  WA",
        "Delta Dental Of AR",
        "Delta Dental Of AZ",
        "Delta Dental of CA",
        "Delta Dental Of CA*",
        "Delta Dental of California",
        "Delta Dental of Colorado",
        "Delta Dental of IL",
        "Delta Dental Of Illinois",
        "Delta Dental of KY",
        "Delta Dental of Mass",
        "Delta Dental of Massachusetts",
        "Delta Dental of Michigan",
        "Delta Dental of Minnesota",
        "Delta Dental of Missouri",
        "Delta Dental of New Jersey",
        "Delta Dental of NJ",
        "DELTA DENTAL OF NJ PPO",
        "Delta Dental of NJ*",
        "Delta Dental of NM",
        "DELTA DENTAL OF NY",
        "DELTA DENTAL OF NY PPO",
        "Delta Dental of OH",
        "Delta Dental Of Ohio",
        "Delta Dental Of Oklahoma",
        "Delta Dental of Oregon(Alaska)",
        "Delta Dental Of PA",
        "DELTA DENTAL OF PA PPO",
        "Delta Dental of Pennsylvania",
        "Delta Dental of VA",
        "Delta Dental of Washington",
        "Delta Dental of WI",
        "Delta Dental of Wisconsin",
        "Delta Dental PA*",
        "Delta Dental TN*",
        "Delta Dental Va",
        "Delta Dental VA*",
        "Delta Dental WA*",
        "Delta Dental-DC",
        "Dental Claims Admin (Regency)",
        "Dental Dental",
        "Dentegra Insruance Company",
        "Dina Dental",
        "Dominion",
        "Dominion Dental",
        "Dominion Dental*",
        "Dominion HMO",
        "EBCBS DENTAL (NON PAR)",
        "EMBLEM PPO 1199",
        "EMBLEM PREFERRED",
        "EMBLEM PREFERRED PLUS",
        "EMPIRE BCBS HEALTHCHOICE (NON PAR)",
        "Equitable Health Dental",
        "Fedelio",
        "FEP Blue Dental",
        "FEP BlueDental",
        "Geha",
        "GEHA (medical)",
        "GEHA Connection",
        "Geha Connection Dental Federal",
        "GEHA DENTAL CLAIMS",
        "GEHA*",
        "GHI",
        "Guardian",
        "Guardian - Group Dental",
        "Guardian Dental",
        "GUARDIAN DENTAL PPO",
        "Guardian*",
        "Guardian/DentalGuard",
        "HEALTHFIRST ESSENTIAL PLAN",
        "HEALTHPLEX PPO (TERM 12/31/23)",
        "HMA-Verdegard",
        "HMSA [UCCI]",
        "Humana",
        "Humana  Value Plus",
        "Humana Comp Benefits-Federal Advantage Plan",
        "Humana Dental",
        "Humana FEDVIP",
        "Humana TeamCare",
        "Humana/Comp Benefits Federal Advantage",
        "LIBERTY COMMERCIAL",
        "Lincoln Financial",
        "Lincoln Financial Group",
        "Line Co.- DNOA",
        "Local 99",
        "Mail Administrator (CFBCBS)",
        "Mail Administrator (CFBCBSR)",
        "Mail Administrator (FEP)",
        "Meritain",
        "Meritain Dental",
        "Met Life",
        "Met Life*",
        "Metlife",
        "MetLife - Federal Dental",
        "Metlife Dental",
        "METLIFE PPO",
        "Metlife TDP Dental Unit",
        "Metro D.C. Paving Industry Employees",
        "Mutual of Omaha",
        "National Elevator Industry",
        "OEBF- Local 99",
        "Premera BCBS",
        "Premera BlueCross BlueShield (Microsoft)",
        "Principal",
        "Principal Life Insurance",
        "Principal*",
        "Principle",
        "regence bcbs ut",
        "Regence Group Administrators",
        "Reliance Standard",
        "Southern Operators Dental",
        "Standard Ins",
        "Standard Ins Comp",
        "Stone And Marble Masons Of Metropolitan Wash DC",
        "Summit",
        "Sun Life",
        "Sun Life Financial",
        "Sunlife",
        "Sunlife Dental Insurance",
        "Sunlife Financial",
        "Sunlife Financial Dental",
        "Sunlife Financial Dental Benefits Group",
        "TeamCare",
        "Tricare Dental Program Claims (UCCI)",
        "UCCI - BCBS LA",
        "UCCI - TRICARE Dent Prog*",
        "UCCI Fed Gov*",
        "UCCI FMDP*",
        "UCCI PPO ST.OF MD.",
        "UCCI*",
        "UHC Dentcare",
        "UHC Healthplex Commercial PPO",
        "UMR",
        "United Concordia",
        "UNITED CONCORDIA - BCBS of LA",
        "United Concordia - TDP",
        "United Concordia - TDP Dental Claims",
        "United Concordia (Highmark BC/BS)",
        "United Concordia (TDP)",
        "UNITED CONCORDIA / WEST VIRGINA CLAIMS",
        "United Concordia Dental",
        "United Concordia Inc.(local 26 ibew)",
        "United Concorida Dental",
        "United Health Care",
        "United Health Care (Med)",
        "United Health Care Discount Plan",
        "United Health Care*",
        "United Healthcare",
        "United Healthcare*",
        "UNUM",
        "Unum Dental",
        "US Health Group (3rd party UHC provider)",
        "WEB-TPA",
    ]
)

# Department and Practice ID by (Office/Doctor Name, Reference/Status). Keys normalized strip(); match case-insensitive.
# (office_doctor_name, reference) -> (department, practice_id)
EV_ALLOCATION_DEPARTMENT_PRACTICE_LOOKUP = {
    ("FREDPEDO", "MCD"): ("Medicaid 180", "6002"),
    ("MUSGROVE", "MCD"): ("Medicaid 180", "6003"),
    ("REISTERS", "MCD"): ("Medicaid 180", "6008"),
    ("FARMGEN", "Commercial"): ("Commercial 120", "6004"),
    ("FREDPEDO", "Commercial"): ("Commercial 120", "6002"),
    ("METAPEDO", "Commercial"): ("Commercial 120", "6006"),
    ("MUSGROVE", "Commercial"): ("Commercial 120", "6003"),
    ("NOLAPEDO", "Commercial"): ("Commercial 120", "6007"),
    ("REISTERS", "Commercial"): ("Commercial 120", "6008"),
    ("GONZALES", "Commercial"): ("Commercial 120", "6005"),
    ("Montefiore", "MCD"): ("Medicaid 100", "7501"),
    ("Montefiore", "Commercial"): ("Commercial 100", "7501"),
    ("Dr. Hoang Viva Smiles", "MCD"): ("Medicaid 160", "9518"),
    ("Dr. Hoang Ismiles", "MCD"): ("Medicaid 160", "9570"),
    ("Dr. Kates", "MCD"): ("Medicaid 160", "9112"),
    ("NADG", "MCD"): ("Medicaid 160", "9193"),
    ("Dr. Erickson", "MCD"): ("Medicaid 80", "9513"),
    ("METAPEDO", "MCD"): ("Medicaid 80", "6006"),
    ("NOLAPEDO", "MCD"): ("Medicaid 80", "6007"),
    ("GONZALES", "MCD"): ("Medicaid 80", "6005"),
    ("Dr. Mansman", "MCD"): ("Medicaid 160", "9122"),
    ("Dr. Susan Park", "MCD"): ("Medicaid 160", "9017"),
}

# Column mapping per format_key: output column name -> input column name (or list of input cols to join).
# Office/Doctor Name is filled only for sl_evening (Office Name). All other formats leave it blank.
EV_ALLOCATION_COLUMN_MAPPING = {
    "erickson": {
        "Location/EntityCode": "Patient Office",
        "Appointment": "Appointment Next Date",
        "Patients Name": "Patient Full Name",
        "DOB": "Patient Birthdate",
        "Patient ID/Chart#": "Patient Primary Code",
        "Insurance": "Insurance Company Name",
        "Policy ID": "InsDetail Subscriber Id",
        "Carrier Phone": "Insurance Company Phone",
        "Subscriber Name": "InsDetal Subscriber",
        "Subscriber DOB": "Subscriber BirthDate",
    },
    "hoang_viva_smiles": {
        "Appointment": "Next Appointment Date",
        "Patients Name": "Patient's Name (Last First)",
        "DOB": "Patient's BirthDate",
        "Patient ID/Chart#": "Patient's ID",
        "Insurance": "Insurance Company Billing Center Name",
        "Policy ID": "Subscriber ID",
    },
    "hoang_ismiles": {
        "Appointment": "Next Appointment Date",
        "Patients Name": "Patient's Name (Last First)",
        "DOB": "Patient's BirthDate",
        "Patient ID/Chart#": "Patient's ID",
        "Insurance": "Insurance Company Billing Center Name",
        "Policy ID": "Subscriber ID",
    },
    "kates": {
        "Location/EntityCode": "Tx Location",
        "Appointment": "Scheduled Appts",
        "Patients Name": "Full Name",
        "DOB": "DOB",
        "Patient ID/Chart#": "Patient ID",
        "Insurance": "Payor",
        "Policy ID": "Member ID",
    },
    "montefiore": {
        "Location/EntityCode": "Next Appointment Including Today Location",
        "Appointment": "Next Appointment Including Today Date",
        "Patients Name": "Patient's Name (Last First)",
        "DOB": "Patient's BirthDate",
        "Patient ID/Chart#": "Patient ID",
        "Insurance": "Insurance Company Billing Center Name",
        "Policy ID": "Subscriber ID",
        "Subscriber Name": "Subscriber Name",
        "Subscriber DOB": "Subscriber Birthdate",
    },
    "ortho": {
        "Location/EntityCode": "Entity Code",
        "Appointment": "Next Appt",
        "Patients Name": "Patient",
        "DOB": "Pats Birth Date",
        "Patient ID/Chart#": "Chart",
        "Insurance": "Carrier",
        "Policy ID": "Insured ID",
        "Carrier Phone": "Phone",
    },
    "sl_evening": {
        "Office/Doctor Name": "Office Name",
        "Appointment": "Future Appt",
        "Patients Name": ["Pats Last Name", "Pats First Name"],
        "DOB": "Pats Birth Date",
        "Insurance": "Carrier Name",
        "Policy ID": ("Pol Employee SSN", "Pol Employee SSN ID"),
        "Carrier Phone": "Carrier Phone",
        "Subscriber Name": "Emp Name",
        "Subscriber DOB": "Employee Birth Date",
    },
    "sl_medicaid": {
        "Appointment": "Future Appt",
        "Patients Name": ["Pats Last Name", "Pats First Name"],
        "DOB": "Pats Birth Date",
        "Insurance": "Carrier Name",
        "Policy ID": ("Pol Employee SSN", "Pol Employee SSN ID"),
        "Carrier Phone": "Carrier Phone",
        "Subscriber Name": ["Emp Last Name", "Emp First Name"],
        "Subscriber DOB": "Employee Birth Date",
        # Office/Doctor Name: not used for sl_medicaid (left blank). Location/EntityCode: extract office_name from "Office Name: <office_name>" in Pats First Name, carry until next.
    },
}


@app.route("/load_reallocation_consolidate", methods=["POST"])
def load_reallocation_consolidate():
    """Load the Current Consolidate File, align remarks, and return available remarks/agents as JSON."""
    global reallocation_consolidate_data, reallocation_consolidate_filename, reallocation_available_remarks, reallocation_available_agents

    try:
        if "consolidate_file" not in request.files:
            return jsonify({"ok": False, "error": "No consolidate file provided."}), 400

        consolidate_file = request.files["consolidate_file"]
        if not consolidate_file or consolidate_file.filename == "":
            return jsonify({"ok": False, "error": "Empty consolidate file."}), 400

        consolidate_filename = secure_filename(consolidate_file.filename)
        consolidate_filepath = os.path.join("/tmp", consolidate_filename)
        consolidate_file.save(consolidate_filepath)

        # Load and align remarks on all sheets
        consolidate_xls = pd.ExcelFile(consolidate_filepath)
        reallocation_consolidate_data = {}
        for sheet in consolidate_xls.sheet_names:
            df = pd.read_excel(consolidate_filepath, sheet_name=sheet)
            if "Remark" in df.columns:
                df["Remark"] = df["Remark"].apply(align_remark)
            reallocation_consolidate_data[sheet] = df

        reallocation_consolidate_filename = consolidate_filename

        # Build available remark list from All Agent Data if present
        remarks = []
        agents = []
        if "All Agent Data" in reallocation_consolidate_data:
            df = reallocation_consolidate_data["All Agent Data"]
            if "Remark" in df.columns:
                remarks = sorted(
                    pd.Series(
                        df["Remark"].dropna().astype(str).str.strip().unique()
                    ).tolist()
                )
            # Only include agents who have Workable remark
            if "Agent Name" in df.columns and "Remark" in df.columns:
                workable_df = df[df["Remark"].astype(str).str.strip() == "Workable"]
                agents = sorted(
                    pd.Series(
                        workable_df["Agent Name"]
                        .dropna()
                        .astype(str)
                        .str.strip()
                        .unique()
                    ).tolist()
                )

        reallocation_available_remarks = remarks
        reallocation_available_agents = agents

        return jsonify(
            {
                "ok": True,
                "filename": reallocation_consolidate_filename,
                "remarks": reallocation_available_remarks,
                "agents": reallocation_available_agents,
            }
        )
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


def align_remark(remark_value):
    """
    Align remark values to standardized forms.
    Maps various remark variations to their standardized equivalents.
    """
    if pd.isna(remark_value) or remark_value == "":
        return remark_value

    # Convert to string and strip whitespace
    remark_str = str(remark_value).strip()

    # Define mapping rules (case-insensitive)
    remark_lower = remark_str.lower()

    # Direct exact matches first
    exact_mappings = {
        "ast": "ATS",
        "ntpb": "NTBP",
    }

    if remark_lower in exact_mappings:
        return exact_mappings[remark_lower]

    # Pattern-based mappings (handle variations with slashes and spaces)
    if "ats" in remark_lower and "qcp" in remark_lower:
        return "ATS"

    if "qcp" in remark_lower and "ats" in remark_lower:
        return "ATS"

    if "qcp" in remark_lower and "hold" in remark_lower:
        return "QCP"

    # QCP variations (with or without slashes/spaces)
    if remark_lower.startswith("qcp") and (
        remark_lower.endswith("qcp") or "/" in remark_lower
    ):
        return "QCP"

    # Keep original if no match found
    return remark_value


# HTML Template for Excel Comparison
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Excel File Comparison Tool</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        
        body { 
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
            background: #f5f7fa;
            min-height: 100vh;
            overflow-x: hidden;
        }
        
        /* Layout Structure */
        .app-container {
            display: flex;
            min-height: 100vh;
        }
        
        /* Sidebar */
        .sidebar {
            width: 280px;
            background: linear-gradient(180deg, #667eea 0%, #764ba2 100%);
            color: white;
            position: fixed;
            height: 100vh;
            overflow-y: auto;
            box-shadow: 4px 0 10px rgba(0,0,0,0.1);
            z-index: 1000;
            transition: transform 0.3s ease;
        }
        
        .sidebar-header {
            padding: 30px 20px;
            border-bottom: 1px solid rgba(255,255,255,0.1);
            text-align: center;
        }
        
        .sidebar-header h1 {
            font-size: 1.5em;
            margin-bottom: 5px;
            font-weight: 700;
        }
        
        .sidebar-header p {
            font-size: 0.9em;
            opacity: 0.8;
        }
        
        .sidebar-menu {
            padding: 10px 0;
        }
        
        .menu-group-header {
            padding: 12px 20px 6px 20px;
            font-weight: 800;
            letter-spacing: 1.2px;
            margin-top: 10px;
        }
        
        .menu-group-header:first-child {
            margin-top: 0;
        }
        
        .menu-item {
            padding: 15px 25px;
            margin: 5px 15px;
            border-radius: 10px;
            cursor: pointer;
            transition: all 0.3s ease;
            display: flex;
            align-items: center;
            gap: 12px;
            font-size: 1em;
            font-weight: 500;
            color: rgba(255,255,255,0.8);
            border: 2px solid transparent;
        }
        
        .menu-item:hover {
            background: rgba(255,255,255,0.1);
            color: white;
            transform: translateX(5px);
        }
        
        .menu-item.active {
            background: rgba(255,255,255,0.2);
            color: white;
            border-color: rgba(255,255,255,0.3);
            box-shadow: 0 4px 15px rgba(0,0,0,0.2);
        }
        
        .menu-item-icon {
            font-size: 1.3em;
            width: 25px;
            text-align: center;
        }
        
        /* Main Content */
        .main-content {
            margin-left: 280px;
            flex: 1;
            display: flex;
            flex-direction: column;
            min-height: 100vh;
        }
        
        /* Header */
        .header {
            background: white;
            padding: 25px 40px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.05);
            position: sticky;
            top: 0;
            z-index: 100;
        }
        
        .header h2 {
            color: #333;
            font-size: 1.8em;
            margin-bottom: 5px;
        }
        
        .header p {
            color: #666;
            font-size: 1em;
        }
        
        /* Content Area */
        .content {
            flex: 1;
            padding: 30px 40px;
            max-width: 1400px;
            width: 100%;
        }
        
        /* Footer */
        .footer {
            background: white;
            padding: 20px 40px;
            text-align: center;
            color: #666;
            border-top: 1px solid #e0e0e0;
            margin-top: auto;
        }
        
        .footer p {
            font-size: 0.9em;
        }
        
        /* Mobile Toggle */
        .mobile-toggle {
            display: none;
            position: fixed;
            top: 20px;
            left: 20px;
            z-index: 1001;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            border: none;
            width: 50px;
            height: 50px;
            border-radius: 50%;
            cursor: pointer;
            box-shadow: 0 4px 15px rgba(0,0,0,0.3);
            font-size: 1.5em;
        }
        
        /* Tab Content */
        .tab-content {
            display: none;
        }
        
        .tab-content.active {
            display: block;
            animation: fadeIn 0.3s ease;
        }
        
        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(10px); }
            to { opacity: 1; transform: translateY(0); }
        }
        
        /* Sections */
        .section { 
            margin: 25px 0; 
            padding: 25px; 
            border: 1px solid #e0e0e0; 
            border-radius: 10px; 
            background: white;
            box-shadow: 0 2px 8px rgba(0,0,0,0.05);
        }
        
        .section h3 { 
            color: #333; 
            margin-bottom: 20px; 
            font-size: 1.4em;
            border-bottom: 2px solid #667eea;
            padding-bottom: 10px;
        }
        
        .form-group { margin: 15px 0; }
        
        label { 
            display: block; 
            margin-bottom: 8px; 
            font-weight: 600; 
            color: #555;
        }
        
        input[type="file"], input[type="text"], select { 
            width: 100%; 
            padding: 12px; 
            border: 2px solid #ddd; 
            border-radius: 8px; 
            font-size: 16px;
            transition: border-color 0.3s;
        }
        
        input[type="file"]:focus, input[type="text"]:focus, select:focus { 
            outline: none; 
            border-color: #667eea; 
        }
        
        button { 
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white; 
            padding: 12px 25px; 
            border: none; 
            border-radius: 8px; 
            cursor: pointer; 
            margin: 5px; 
            font-size: 16px;
            font-weight: 600;
            transition: transform 0.2s;
        }
        
        button:hover { 
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(0,0,0,0.2);
        }
        
        .file-status { 
            background: #f8f9fa; 
            padding: 15px; 
            border-radius: 8px; 
            margin: 15px 0; 
            border-left: 4px solid #667eea;
        }
        
        .status-success { 
            background: #d4edda; 
            color: #155724; 
            border-color: #c3e6cb; 
        }
        
        .status-info { 
            background: #d1ecf1; 
            color: #0c5460; 
            border-color: #bee5eb; 
        }
        
        .status-message {
            background: #f3e5f5;
            border: 2px solid #9c27b0;
            color: #4a148c;
            padding: 20px;
            border-radius: 10px;
            margin: 15px 0;
            font-size: 16px;
            line-height: 1.6;
            white-space: pre-line;
            box-shadow: 0 2px 8px rgba(156, 39, 176, 0.2);
        }
        
        .reset-btn {
            background: linear-gradient(135deg, #ff6b6b, #ee5a52);
            color: white;
            border: none;
            padding: 12px 24px;
            border-radius: 8px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 600;
            transition: all 0.3s ease;
            box-shadow: 0 4px 15px rgba(255, 107, 107, 0.3);
        }
        
        .reset-btn:hover {
            background: linear-gradient(135deg, #ff5252, #d32f2f);
            transform: translateY(-2px);
            box-shadow: 0 6px 20px rgba(255, 107, 107, 0.4);
        }
        
        .comparison-results { 
            background: #1e1e1e; 
            color: #f8f8f2; 
            padding: 20px; 
            border-radius: 8px; 
            white-space: pre-wrap; 
            font-family: 'Courier New', monospace; 
            max-height: 400px; 
            overflow-y: auto;
            border: 1px solid #333;
        }
        
        .two-column { 
            display: grid; 
            grid-template-columns: 1fr 1fr; 
            gap: 20px; 
        }
        
        .loading { 
            display: none; 
            text-align: center; 
            padding: 20px; 
        }
        
        .spinner { 
            border: 4px solid #f3f3f3; 
            border-top: 4px solid #667eea; 
            border-radius: 50%; 
            width: 40px; 
            height: 40px; 
            animation: spin 1s linear infinite; 
            margin: 0 auto;
        }
        
        @keyframes spin { 
            0% { transform: rotate(0deg); } 
            100% { transform: rotate(360deg); } 
        }
        
        /* Processing Modal Overlay */
        .processing-modal-overlay {
            display: none;
            position: fixed;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            background: rgba(0, 0, 0, 0.7);
            backdrop-filter: blur(5px);
            z-index: 9999;
            justify-content: center;
            align-items: center;
        }
        
        .processing-modal-overlay.show {
            display: flex;
        }
        
        .processing-modal {
            background: white;
            border-radius: 20px;
            padding: 40px;
            max-width: 400px;
            width: 90%;
            text-align: center;
            box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
            animation: slideUp 0.3s ease;
        }
        
        @keyframes slideUp {
            from {
                transform: translateY(30px);
                opacity: 0;
            }
            to {
                transform: translateY(0);
                opacity: 1;
            }
        }
        
        .processing-modal .modal-spinner {
            border: 5px solid #f3f3f3;
            border-top: 5px solid #667eea;
            border-radius: 50%;
            width: 60px;
            height: 60px;
            animation: spin 1s linear infinite;
            margin: 0 auto 20px;
        }
        
        .processing-modal h3 {
            color: #333;
            margin-bottom: 15px;
            font-size: 1.5em;
        }
        
        .processing-modal p {
            color: #666;
            font-size: 1.1em;
            margin: 0;
        }
        
        
        .processing-modal .processing-dots {
            display: inline-block;
            animation: dots 1.5s steps(4, end) infinite;
        }
        
        .processing-modal .processing-dots::after {
            content: '...';
            animation: dots 1.5s steps(4, end) infinite;
        }
        
        @keyframes dots {
            0%, 20% { content: '.'; }
            40% { content: '..'; }
            60%, 100% { content: '...'; }
        }
        
        /* Toast Notification */
        .toast {
            position: fixed;
            top: 20px;
            right: 20px;
            background: #4caf50;
            color: white;
            padding: 16px 24px;
            border-radius: 8px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.15);
            z-index: 10000;
            display: none;
            max-width: 400px;
        }
        .toast.error {
            background: #f44336;
        }
        .toast.show {
            display: block;
            animation: slideInRight 0.3s ease;
        }
        @keyframes slideInRight {
            from {
                transform: translateX(400px);
                opacity: 0;
            }
            to {
                transform: translateX(0);
                opacity: 1;
            }
        }
        .toast-close {
            float: right;
            font-weight: bold;
            cursor: pointer;
            margin-left: 15px;
        }
        
        /* Responsive Design */
        @media (max-width: 968px) {
            .sidebar {
                transform: translateX(-100%);
            }
            
            .sidebar.active {
                transform: translateX(0);
            }
            
            .main-content {
                margin-left: 0;
            }
            
            .mobile-toggle {
                display: block;
            }
            
            .two-column {
                grid-template-columns: 1fr;
            }
        }
    </style>
</head>
<body>
    <!-- Toast Notification -->
    <div id="toast" class="toast">
        <span id="toast-message"></span>
        <span class="toast-close" onclick="hideToast()">&times;</span>
    </div>

    <!-- Processing Modal Overlay -->
    <div id="processing-modal-overlay" class="processing-modal-overlay">
        <div class="processing-modal">
            <div class="modal-spinner"></div>
            <h3 id="processing-title">Processing</h3>
            <p id="processing-message">Please wait while we process your request<span class="processing-dots">...</span></p>
        </div>
    </div>

    <!-- Mobile Toggle Button -->
    <button class="mobile-toggle" onclick="toggleSidebar()">☰</button>

    <div class="app-container">
        <!-- Sidebar -->
        <div class="sidebar" id="sidebar">
            <div class="sidebar-header">
                <h1>📊 Excel Tools</h1>
                <p>Automation Suite</p>
            </div>
            <nav class="sidebar-menu">
                <div class="menu-group-header">Imagen Allocation Automation</div>
                <div class="menu-item {% if active_tab == 'appointment' %}active{% endif %}" onclick="switchTab('appointment')">
                    <span>Appointment Report</span>
                </div>
                <div class="menu-item {% if active_tab == 'conversion' %}active{% endif %}" onclick="switchTab('conversion')">
                    <span>Conversion Report</span>
                </div>
                <div class="menu-item {% if active_tab == 'smartassist' %}active{% endif %}" onclick="switchTab('smartassist')">
                    <span>Smart Assist Report</span>
                </div>
                <div class="menu-item {% if active_tab == 'comparison' %}active{% endif %}" onclick="switchTab('comparison')">
                    <span>Comparison Tool</span>
                </div>
                <div class="menu-item {% if active_tab == 'reallocation' %}active{% endif %}" onclick="switchTab('reallocation')">
                    <span>Generate Reallocation Data</span>
                </div>
                <div class="menu-item {% if active_tab == 'masterallocationbuilder' %}active{% endif %}" onclick="switchTab('masterallocationbuilder')">
                    <span>Master Allocation Builder</span>
                </div>
                <div class="menu-item {% if active_tab == 'airpay' %}active{% endif %}" onclick="switchTab('airpay')">
                    <span>AirPay Report</span>
                </div>
                <div class="menu-item" onclick="window.location.href='/imagen-row'">
                    <span>Imagen Row Form</span>
                </div>
                <div class="menu-item" onclick="window.location.href='/nh-dental'">
                    <span>NH Dental Form</span>
                </div>

                <div class="menu-group-header">General Automation</div>
                <div class="menu-item {% if active_tab == 'general' %}active{% endif %}" onclick="switchTab('general')">
                    <span>General Comparison</span>
                </div>
                <div class="menu-item {% if active_tab == 'removeduplicate' %}active{% endif %}" onclick="switchTab('removeduplicate')">
                    <span>Remove Duplicates</span>
                </div>
                <div class="menu-item {% if active_tab == 'datacleanser' %}active{% endif %}" onclick="switchTab('datacleanser')">
                    <span>Data Cleanser</span>
                </div>
                <div class="menu-item {% if active_tab == 'agentremarktransfer' %}active{% endif %}" onclick="switchTab('agentremarktransfer')">
                    <span>Agent & Remark Transfer</span>
                </div>
                <div class="menu-item {% if active_tab == 'remarks' %}active{% endif %}" onclick="switchTab('remarks')">
                    <span>Update Remarks</span>
                </div>
                {# <div class="menu-item {% if active_tab == 'insurance' %}active{% endif %}" onclick="switchTab('insurance')">
                    <span>Insurance Formatting</span>
                </div> #}
                <div class="menu-item {% if active_tab == 'agentproductivity' %}active{% endif %}" onclick="switchTab('agentproductivity')">
                    <span>Agent Productivity Tracker</span>
                </div>

                <div class="menu-group-header">EV Allocation Automation</div>
                <div class="menu-item {% if active_tab == 'evallocation' %}active{% endif %}" onclick="switchTab('evallocation')">
                    <span>EV Allocation Report</span>
                </div>

                <div class="menu-group-header">Dental BV Allocation Automation</div>
                <div class="menu-item {% if active_tab == 'dentalbv' %}active{% endif %}" onclick="switchTab('dentalbv')">
                    <span>Dental BV Report</span>
                </div>

                <div class="menu-group-header">NH Allocation Automation</div>
                <div class="menu-item {% if active_tab == 'nhallocation' %}active{% endif %}" onclick="switchTab('nhallocation')">
                    <span>NH Allocation Report</span>
                </div>
            </nav>
        </div>

        <!-- Main Content -->
        <div class="main-content">
            <div class="header">
                <h2 id="page-title">
                    {% if active_tab == 'comparison' %}🔄 Comparison Tool
                    {% elif active_tab == 'conversion' %}📋 Conversion Report Formatting
                    {% elif active_tab == 'insurance' %}🦷 Insurance Name Formatting
                    {% elif active_tab == 'remarks' %}📝 Update Remarks
                    {% elif active_tab == 'appointment' %}📅 Appointment Report Formatting
                    {% elif active_tab == 'smartassist' %}🤖 Smart Assist Report Formatting
                    {% elif active_tab == 'consolidate' %}📊 Consolidate Report
                    {% elif active_tab == 'reallocation' %}♻️ Generate Reallocation Data
                    {% elif active_tab == 'masterallocationbuilder' %}🧱 Master Allocation Builder
                    {% elif active_tab == 'airpay' %}✈️ AirPay Report
                    {% elif active_tab == 'general' %}🧭 General Comparison
                    {% elif active_tab == 'removeduplicate' %}📑 Remove Duplicates
                    {% elif active_tab == 'datacleanser' %}🧹 Data Cleanser
                    {% elif active_tab == 'agentremarktransfer' %}🔄 Agent & Remark Transfer
                    {% elif active_tab == 'agentproductivity' %}📊 Agent Productivity Tracker
                    {% elif active_tab == 'evallocation' %}📋 EV Allocation report
                    {% elif active_tab == 'dentalbv' %}🦷 Dental BV Report
                    {% elif active_tab == 'nhallocation' %}🏥 NH Allocation Report
                    {% else %}🔄 Comparison Tool
                    {% endif %}
                </h2>
                <p id="page-description">
                    {% if active_tab == 'comparison' %}Compare Patient IDs and add insurance columns
                    {% elif active_tab == 'conversion' %}Format and process conversion reports
                    {% elif active_tab == 'insurance' %}Standardize insurance carrier names
                    {% elif active_tab == 'remarks' %}Add remarks to appointments
                    {% elif active_tab == 'appointment' %}Format appointment report insurance columns
                    {% elif active_tab == 'smartassist' %}Format smart assist report insurance columns
                    {% elif active_tab == 'consolidate' %}Consolidate master and daily report files
                    {% elif active_tab == 'reallocation' %}Generate reallocation data from consolidate file
                    {% elif active_tab == 'masterallocationbuilder' %}Build Work Done file from uploaded files with sheet/date filtering
                    {% elif active_tab == 'airpay' %}Upload all four labeled files and process them in one click
                    {% elif active_tab == 'general' %}Compare two files and update primary rows on match
                    {% elif active_tab == 'removeduplicate' %}Remove duplicate rows by selected column combination
                    {% elif active_tab == 'datacleanser' %}Remove selected values from a column and create clean/removed sheets
                    {% elif active_tab == 'agentremarktransfer' %}Transfer Agent Name to Agent 1 and Remark to Remark 1
                    {% elif active_tab == 'agentproductivity' %}Calculate agent productivity based on remark values and working days
                    {% elif active_tab == 'evallocation' %}Upload multiple files (identified by name), then generate output file
                    {% elif active_tab == 'dentalbv' %}3-step process to generate Dental BV report
                    {% elif active_tab == 'nhallocation' %}Upload two files, filter remarks, and merge into NH allocation report
                    {% else %}Compare Patient IDs and add insurance columns
                    {% endif %}
                </p>
            </div>

            <div class="content">
            <!-- Tab 1: Comparison Tool -->
            <div id="comparison-tab" class="tab-content {% if active_tab == 'comparison' %}active{% endif %}">
                <div class="section">
                    <h3>🔄 Comparison Tool</h3>
                    <p>Step 1: Merge two files to create Appointment Report. Step 2: Upload Smart Assist file. Step 3: Compare and add insurance columns.</p>
                </div>

            <!-- STEP 1: Merge Files Section -->
            <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                <h3>📋 STEP 1: Merge Files to Create Appointment Report</h3>
                <p style="margin-bottom: 15px;">Upload two files that will be merged by matching columns (e.g., "PAT ID" will match "Patient ID").</p>
                
                <div class="two-column">
                    <div>
                        <h4>File 1</h4>
                        <form action="/upload_merge_file1" method="post" enctype="multipart/form-data" id="merge-file1-form">
                            <div class="form-group">
                                <label for="merge_file1">Select File 1:</label>
                                <input type="file" id="merge_file1" name="file" accept=".xlsx,.xls" required>
                            </div>
                            <button type="submit" id="merge-file1-btn" {% if merge_file1_filename %}style="background: #28a745;"{% endif %}>
                                {% if merge_file1_filename %}✅ File 1 Uploaded{% else %}📤 Upload File 1{% endif %}
                            </button>
                        </form>
                        <div class="loading" id="merge-file1-loading">
                            <div class="spinner"></div>
                            <p>Processing File 1...</p>
                        </div>
                        {% if merge_file1_filename %}
                        <div class="status-success" style="margin-top: 10px;">
                            ✅ {{ merge_file1_filename }}<br>
                            📋 {{ merge_file1_data.keys() | list | length if merge_file1_data else 0 }} sheet(s)
                        </div>
                        {% endif %}
                    </div>
                    
                    <div>
                        <h4>File 2</h4>
                        <form action="/upload_merge_file2" method="post" enctype="multipart/form-data" id="merge-file2-form">
                            <div class="form-group">
                                <label for="merge_file2">Select File 2:</label>
                                <input type="file" id="merge_file2" name="file" accept=".xlsx,.xls" required>
                            </div>
                            <button type="submit" id="merge-file2-btn" {% if merge_file2_filename %}style="background: #28a745;"{% endif %}>
                                {% if merge_file2_filename %}✅ File 2 Uploaded{% else %}📤 Upload File 2{% endif %}
                            </button>
                        </form>
                        <div class="loading" id="merge-file2-loading">
                            <div class="spinner"></div>
                            <p>Processing File 2...</p>
                        </div>
                        {% if merge_file2_filename %}
                        <div class="status-success" style="margin-top: 10px;">
                            ✅ {{ merge_file2_filename }}<br>
                            📋 {{ merge_file2_data.keys() | list | length if merge_file2_data else 0 }} sheet(s)
                    </div>
                        {% endif %}
                </div>
            </div>

                {% if merge_file1_filename and merge_file2_filename %}
                <div style="margin-top: 20px; text-align: center;">
                    <form action="/merge_files" method="post" id="merge-form">
                        <button type="submit" id="merge-btn" style="background: #667eea; color: white; padding: 12px 30px; font-size: 16px; border: none; border-radius: 6px; cursor: pointer;">
                            🔗 Merge Files → Create Merged Appointment Report
                        </button>
                    </form>
                    <div class="loading" id="merge-loading">
                        <div class="spinner"></div>
                        <p>Merging files...</p>
                </div>
            </div>
            {% endif %}

                {% if merge_result %}
                <div class="status-message" style="margin-top: 15px;">
                    {{ merge_result | safe }}
                        </div>
                    {% endif %}
            </div>

            <!-- STEP 2: Upload Smart Assist File Section -->
            <div class="section" style="border: 2px solid {% if raw_data %}#28a745{% else %}#ffc107{% endif %}; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: {% if raw_data %}#f0fff4{% else %}#fffbf0{% endif %};">
                <h3>📁 STEP 2: Upload Smart Assist File</h3>
                <p style="margin-bottom: 15px;">Upload the Smart Assist file that will be compared with the Merged Appointment Report.</p>
                
                <form action="/upload_previous" method="post" enctype="multipart/form-data" id="previous-form">
                    <div class="form-group">
                        <label for="previous_file">Select Smart Assist Excel File:</label>
                        <input type="file" id="previous_file" name="file" accept=".xlsx,.xls" required {% if not raw_data %}disabled{% endif %}>
                    </div>
                    <button type="submit" id="previous-btn" {% if not raw_data %}disabled style="background: #ccc; cursor: not-allowed;"{% endif %}>
                        📤 Upload Smart Assist File
                    </button>
                </form>
                <div class="loading" id="previous-loading">
                    <div class="spinner"></div>
                    <p>Processing Smart Assist file...</p>
                </div>
                    
                    {% if previous_filename %}
                <div class="status-success" style="margin-top: 10px;">
                    ✅ {{ previous_filename }}<br>
                    📋 {{ previous_data.keys() | list | length if previous_data else 0 }} sheet(s)
                        </div>
                {% elif not raw_data %}
                <div class="status-info" style="margin-top: 10px;">
                    ⏳ Please complete Step 1 first (merge files to create Appointment Report)
                        </div>
                    {% endif %}
            </div>

            <!-- STEP 3: Compare Section -->
            <div class="section" style="border: 2px solid {% if raw_data and previous_data %}#28a745{% else %}#6c757d{% endif %}; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: {% if raw_data and previous_data %}#f0fff4{% else %}#f8f9fa{% endif %};">
                <h3>🔄 STEP 3: Compare Files</h3>
                <p style="margin-bottom: 15px;">Compare Patient ID from Merged Appointment Report with Patient ID from Smart Assist file. When matched, insurance columns will be added to the Smart Assist file.</p>
                
            {% if raw_data and previous_data %}
                <form action="/compare" method="post" id="compare-form">
                    <div class="form-group">
                        <label for="raw_sheet">Select Merged Appointment Report Sheet:</label>
                        <select id="raw_sheet" name="raw_sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                            {% for sheet_name in raw_data.keys() %}
                                <option value="{{ sheet_name }}">{{ sheet_name }}</option>
                            {% endfor %}
                        </select>
                    </div>
                    <div class="form-group">
                        <label for="previous_sheet">Select Smart Assist File Sheet:</label>
                        <select id="previous_sheet" name="previous_sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                            {% for sheet_name in previous_data.keys() %}
                                <option value="{{ sheet_name }}">{{ sheet_name }}</option>
                            {% endfor %}
                        </select>
                    </div>
                    <button type="submit" id="compare-btn">🔄 Compare and Add Insurance Columns</button>
                </form>
                <div class="loading" id="compare-loading">
                    <div class="spinner"></div>
                    <p>Comparing files...</p>
                </div>
                {% else %}
                <div class="status-info">
                    {% if not raw_data %}
                        ⏳ Please complete Step 1 first (merge files to create Appointment Report)
                    {% elif not previous_data %}
                        ⏳ Please complete Step 2 first (upload Smart Assist file)
                    {% endif %}
                </div>
                {% endif %}
            </div>

            <!-- Status Messages -->
            {% if comparison_result %}
            <div class="section">
                <h3>📢 Status Messages</h3>
                <div class="status-message">
                    {{ comparison_result | safe }}
                </div>
            </div>
            {% endif %}

            <!-- Results Section -->
            <div class="section">
                <h3>📝 Comparison Results</h3>
                <div class="comparison-results" id="results">
                    {% if comparison_result %}
                        {{ comparison_result }}
                    {% else %}
                        Upload both files and click "Compare and Add Insurance Columns" to see results...
                    {% endif %}
                </div>
            </div>

            <!-- Download Section -->
            {% if comparison_result and 'Comparison completed successfully' in comparison_result %}
            <div class="section">
                <h3>💾 Download Results</h3>
                <form action="/download_result" method="post" id="comparison-download-form">
                    <div class="form-group">
                        <label for="output_filename">Output filename (optional):</label>
                        <input type="text" id="output_filename" name="filename" 
                               placeholder="comparison_result.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                    </div>
                    <input type="hidden" id="comparison_local_date" name="local_system_date" value="">
                    <button type="submit" id="comparison-download-btn">💾 Download Result File</button>
                </form>
            </div>
            {% endif %}

            <!-- Reset Section -->
            <div class="section">
                <h3>🔄 Reset Comparison Tool</h3>
                <p>Clear all uploaded files and reset the comparison tool to start fresh.</p>
                <form action="/reset_comparison" method="post" onsubmit="return confirm('Are you sure you want to reset the comparison tool? This will clear all uploaded files and data.')">
                    <button type="submit" class="reset-btn">🗑️ Reset Comparison Tool</button>
                </form>
            </div>
            </div>

            <!-- Tab: Master Allocation Builder -->
            <div id="masterallocationbuilder-tab" class="tab-content {% if active_tab == 'masterallocationbuilder' %}active{% endif %}">
                <div class="section">
                    <h3>🧱 Master Allocation Builder</h3>
                    <p>Step 1: Upload Day, Night and NTBP consolidated files from allocation tool, pick one sheet per file, exclude Appointment Date/Remark values, dedupe by Patient ID using remark priority, and generate Work Done file.</p>
                </div>

                <div class="section">
                    <h3>📁 Step 1A: Upload Excel Files</h3>
                    <form action="/upload_master_allocation_builder_step1" method="post" enctype="multipart/form-data" id="mab-step1-upload-form">
                        <div class="form-group">
                            <label for="mab_step1_files">Select files (multiple allowed):</label>
                            <input type="file" id="mab_step1_files" name="files" accept=".xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="mab-step1-upload-btn">📤 Upload Files</button>
                    </form>
                </div>

                {% if mab_step1_files and mab_step1_files|length > 0 %}
                <div class="section">
                    <h3>📋 Step 1B: Select Sheet Per File</h3>
                    <form action="/load_master_allocation_builder_step1_dates" method="post" id="mab-step1-sheet-form">
                        {% for file_info in mab_step1_files %}
                        <div class="form-group">
                            <label for="mab_sheet_{{ loop.index0 }}">{{ file_info.filename }} — Select sheet:</label>
                            <select id="mab_sheet_{{ loop.index0 }}" name="sheet_{{ loop.index0 }}" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                {% for sheet_name in file_info.sheet_names %}
                                <option value="{{ sheet_name }}" {% if file_info.selected_sheet == sheet_name %}selected{% endif %}>{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        {% endfor %}
                        <div style="display: flex; gap: 10px; flex-wrap: wrap;">
                            <button type="submit" id="mab-step1-load-dates-btn">🔎 Load Appointment Dates</button>
                            <button type="submit" id="mab-step1-combined-download-btn"
                                    formaction="/download_master_allocation_builder_step1_combined"
                                    formmethod="post">
                                💾 Download Combined File
                            </button>
                        </div>
                    </form>
                </div>
                {% endif %}

                {% if mab_step1_unique_appointment_dates and mab_step1_unique_appointment_dates|length > 0 %}
                <div class="section">
                    <h3>🗓️ Step 1C: Exclude Appointment Dates</h3>
                    <form action="/generate_master_allocation_builder_step1" method="post" id="mab-step1-generate-form">
                        {% for file_info in mab_step1_files %}
                        <input type="hidden" name="sheet_{{ loop.index0 }}" value="{{ file_info.selected_sheet }}">
                        {% endfor %}
                        <div style="max-height: 240px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 10px; background: #fff;">
                            {% for date_val in mab_step1_unique_appointment_dates %}
                            <label style="display: block; padding: 2px 0;">
                                <input type="checkbox" name="exclude_dates" value="{{ date_val }}"
                                       {% if date_val in mab_step1_excluded_appointment_dates %}checked{% endif %}>
                                {{ date_val }}
                            </label>
                            {% endfor %}
                        </div>
                        <small>Checked dates will be excluded from Work Done output.</small>
                        {% if mab_step1_unique_remarks and mab_step1_unique_remarks|length > 0 %}
                        <h4 style="margin-top: 16px;">🏷️ Exclude Remarks</h4>
                        <div style="max-height: 240px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 10px; background: #fff;">
                            {% for remark_val in mab_step1_unique_remarks %}
                            <label style="display: block; padding: 2px 0;">
                                <input type="checkbox" name="exclude_remarks" value="{{ remark_val }}"
                                       {% if remark_val|lower in mab_step1_excluded_remarks %}checked{% endif %}>
                                {{ remark_val }}
                            </label>
                            {% endfor %}
                        </div>
                        <small>Checked Remarks will be excluded before duplicate removal.</small>
                        {% endif %}
                        <div style="margin-top: 12px;">
                            <button type="submit" id="mab-step1-generate-btn">🚀 Generate Cleaned Work Done File</button>
                        </div>
                    </form>
                </div>
                {% endif %}

                {% if mab_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">{{ mab_result | safe }}</div>
                </div>
                {% endif %}

                {% if mab_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ mab_output }}
                    </div>
                </div>
                {% endif %}

                {% if mab_step1_work_done_data %}
                <div class="section">
                    <h3>💾 Download Step 1 Output</h3>
                    <form action="/download_master_allocation_builder_step1" method="post" id="mab-step1-download-form">
                        <div class="form-group">
                            <label for="mab_step1_output_filename">Output filename (optional):</label>
                            <input type="text" id="mab_step1_output_filename" name="filename"
                                   placeholder="Work Done MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="mab-step1-download-btn">💾 Download Work Done File</button>
                    </form>
                </div>
                {% endif %}

                <div class="section" style="border-top: 2px dashed #dcdcdc; margin-top: 20px; padding-top: 20px;">
                    <h3>📦 Step 2: Previous Allocation Master File</h3>
                    <p>Upload yesterdays allocation file and  NTC /NTBP allocation file, choose one sheet per file, keep selected Agent Name values, and dedupe by Patient ID with remark priority.</p>
                </div>

                <div class="section">
                    <h3>📁 Step 2A: Upload Excel Files</h3>
                    <form action="/upload_master_allocation_builder_step2" method="post" enctype="multipart/form-data" id="mab-step2-upload-form">
                        <div class="form-group">
                            <label for="mab_step2_files">Select files (multiple allowed):</label>
                            <input type="file" id="mab_step2_files" name="files" accept=".xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="mab-step2-upload-btn">📤 Upload Step 2 Files</button>
                    </form>
                </div>

                {% if mab_step2_files and mab_step2_files|length > 0 %}
                <div class="section">
                    <h3>📋 Step 2B: Select Sheets</h3>
                    <form action="/load_master_allocation_builder_step2_values" method="post" id="mab-step2-sheet-form">
                        {% for file_info in mab_step2_files %}
                        <div class="form-group">
                            <label for="mab_step2_sheet_{{ loop.index0 }}">{{ file_info.filename }} — Select sheet:</label>
                            <select id="mab_step2_sheet_{{ loop.index0 }}" name="step2_sheet_{{ loop.index0 }}" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                {% for sheet_name in file_info.sheet_names %}
                                <option value="{{ sheet_name }}" {% if file_info.selected_sheet == sheet_name %}selected{% endif %}>{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        {% endfor %}

                        <button type="submit" id="mab-step2-load-values-btn">🔎 Load Agent Name Values</button>
                    </form>
                </div>
                {% endif %}

                {% if mab_step2_unique_filter_values and mab_step2_unique_filter_values|length > 0 %}
                <div class="section">
                    <h3>🏷️ Step 2C: Select Values to Include</h3>
                    <form action="/generate_master_allocation_builder_step2" method="post" id="mab-step2-generate-form">
                        {% for file_info in mab_step2_files %}
                        <input type="hidden" name="step2_sheet_{{ loop.index0 }}" value="{{ file_info.selected_sheet }}">
                        {% endfor %}
                        <div style="max-height: 240px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 10px; background: #fff;">
                            {% for val in mab_step2_unique_filter_values %}
                            <label style="display: block; padding: 2px 0;">
                                <input type="checkbox" name="step2_selected_values" value="{{ val }}"
                                       {% if val|lower in mab_step2_selected_filter_values %}checked{% endif %}>
                                {{ val }}
                            </label>
                            {% endfor %}
                        </div>
                        <small>Only selected Agent Name values will be included in output.</small>
                        <div style="margin-top: 12px;">
                            <button type="submit" id="mab-step2-generate-btn">🚀 Generate Previous Allocation Master File</button>
                        </div>
                    </form>
                </div>
                {% endif %}

                {% if mab_step2_result %}
                <div class="section">
                    <h3>📢 Step 2 Status</h3>
                    <div class="status-message">{{ mab_step2_result | safe }}</div>
                </div>
                {% endif %}

                {% if mab_step2_output %}
                <div class="section">
                    <h3>📝 Step 2 Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ mab_step2_output }}
                    </div>
                </div>
                {% endif %}

                {% if mab_step2_master_data %}
                <div class="section">
                    <h3>💾 Download Step 2 Output</h3>
                    <form action="/download_master_allocation_builder_step2" method="post" id="mab-step2-download-form">
                        <div class="form-group">
                            <label for="mab_step2_output_filename">Output filename (optional):</label>
                            <input type="text" id="mab_step2_output_filename" name="filename"
                                   placeholder="Previous Allocation Master MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="mab-step2-download-btn">💾 Download Previous Allocation Master File</button>
                    </form>
                </div>
                {% endif %}

                <div class="section" style="border-top: 2px dashed #dcdcdc; margin-top: 20px; padding-top: 20px;">
                    <h3>🔗 Step 3: Merge Comparison Tool Output with Step 1</h3>
                    <p>Upload Comparison Tool output, remove overlapping Patient IDs using Step 1 as reference, then merge remaining rows with complete Step 1 data.</p>
                </div>

                <div class="section">
                    <h3>📁 Step 3A: Upload Comparison Tool Output File</h3>
                    {% if not mab_step1_work_done_data or not mab_step2_master_data %}
                    <p style="color: #b00020; margin-bottom: 10px;">Complete Step 1 and Step 2 first to enable Step 3.</p>
                    {% endif %}
                    <form action="/upload_master_allocation_builder_step3" method="post" enctype="multipart/form-data" id="mab-step3-upload-form">
                        <div class="form-group">
                            <label for="mab_step3_file">Comparison Tool output file:</label>
                            <input type="file" id="mab_step3_file" name="file" accept=".xlsx,.xls" required {% if not mab_step1_work_done_data or not mab_step2_master_data %}disabled{% endif %}>
                        </div>
                        <button type="submit" id="mab-step3-upload-btn" {% if not mab_step1_work_done_data or not mab_step2_master_data %}disabled{% endif %}>📤 Upload Step 3 File</button>
                    </form>
                </div>

                {% if mab_step3_comparison_file %}
                <div class="section">
                    <h3>📋 Step 3B: Select Sheet and Generate Merged Output</h3>
                    <form action="/generate_master_allocation_builder_step3" method="post" id="mab-step3-generate-form">
                        <div class="form-group">
                            <label for="mab_step3_sheet">{{ mab_step3_comparison_file.filename }} — Select sheet:</label>
                            <select id="mab_step3_sheet" name="step3_sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                {% for sheet_name in mab_step3_comparison_file.sheet_names %}
                                <option value="{{ sheet_name }}" {% if mab_step3_comparison_file.selected_sheet == sheet_name %}selected{% endif %}>{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        <button type="submit" id="mab-step3-generate-btn">🚀 Generate Step 3 Merged File</button>
                    </form>
                </div>
                {% endif %}

                {% if mab_step3_result %}
                <div class="section">
                    <h3>📢 Step 3 Status</h3>
                    <div class="status-message">{{ mab_step3_result | safe }}</div>
                </div>
                {% endif %}

                {% if mab_step3_output %}
                <div class="section">
                    <h3>📝 Step 3 Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ mab_step3_output }}
                    </div>
                </div>
                {% endif %}

                {% if mab_step3_merged_data %}
                <div class="section">
                    <h3>💾 Download Step 3 Output</h3>
                    <form action="/download_master_allocation_builder_step3" method="post" id="mab-step3-download-form">
                        <div class="form-group">
                            <label for="mab_step3_output_filename">Output filename (optional):</label>
                            <input type="text" id="mab_step3_output_filename" name="filename"
                                   placeholder="Master Allocation Builder Step-3 Merged MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="mab-step3-download-btn">💾 Download Step 3 Merged File</button>
                    </form>
                </div>
                {% endif %}

                <div class="section" style="border-top: 2px dashed #dcdcdc; margin-top: 20px; padding-top: 20px;">
                    <h3>🏁 Step 4: Final Master Allocation File</h3>
                    <p>Compare Step 3 output against Step 2 output, keep Step 2 for overlapping Patient IDs, and merge unique Step 3 rows into final master.</p>
                </div>

                <div class="section">
                    <h3>🚀 Step 4A: Generate Final Master Allocation</h3>
                    {% if not mab_step2_master_data or not mab_step3_merged_data %}
                    <p style="color: #b00020; margin-bottom: 10px;">Complete Step 2 and Step 3 first to enable Step 4.</p>
                    {% endif %}
                    <form action="/generate_master_allocation_builder_step4" method="post" id="mab-step4-generate-form">
                        <button type="submit" id="mab-step4-generate-btn" {% if not mab_step2_master_data or not mab_step3_merged_data %}disabled{% endif %}>🚀 Generate Final Master Allocation File</button>
                    </form>
                </div>

                {% if mab_step4_result %}
                <div class="section">
                    <h3>📢 Step 4 Status</h3>
                    <div class="status-message">{{ mab_step4_result | safe }}</div>
                </div>
                {% endif %}

                {% if mab_step4_output %}
                <div class="section">
                    <h3>📝 Step 4 Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ mab_step4_output }}
                    </div>
                </div>
                {% endif %}

                {% if mab_step4_final_data %}
                <div class="section">
                    <h3>💾 Download Step 4 Output</h3>
                    <form action="/download_master_allocation_builder_step4" method="post" id="mab-step4-download-form">
                        <div class="form-group">
                            <label for="mab_step4_output_filename">Output filename (optional):</label>
                            <input type="text" id="mab_step4_output_filename" name="filename"
                                   placeholder="Final Master Allocation MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="mab-step4-download-btn">💾 Download Final Master Allocation File</button>
                    </form>
                </div>
                {% endif %}

                <div class="section">
                    <h3>🔄 Reset Master Allocation Builder</h3>
                    <p>Clear all uploaded files and generated Step 1 output.</p>
                    <form action="/reset_master_allocation_builder" method="post" onsubmit="return confirm('Reset Master Allocation Builder and clear all data?');">
                        <button type="submit" class="reset-btn">🗑️ Reset Master Allocation Builder</button>
                    </form>
                </div>
            </div>

            <!-- Tab: AirPay Report -->
            <div id="airpay-tab" class="tab-content {% if active_tab == 'airpay' %}active{% endif %}">
                <div class="section">
                    <h3>✈️ AirPay Report</h3>
                    <p>Upload all labeled files, then click Process All. Step 5 Day/Night combine, Step 6 IV Consolidate, and Before Allocation (Eligible Updated Remark × IV, then × Day/Night Combined) run as part of Process All.</p>
                </div>

                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Upload All Files</h3>
                    <form action="/upload_airpay_all" method="post" enctype="multipart/form-data" id="airpay-all-form">
                        <div class="form-group">
                            <label for="airpay_file"><strong>1. AirPay Appointments CSV</strong> (.csv)</label>
                            <input type="file" id="airpay_file" name="airpay_file" accept=".csv" required>
                        </div>
                        <div class="form-group">
                            <label for="appointment_file"><strong>2. Appointment Report</strong> (.xlsx, .xls)</label>
                            <input type="file" id="appointment_file" name="appointment_file" accept=".xlsx,.xls" required>
                        </div>
                        <div class="form-group">
                            <label for="conversion_file"><strong>3. Conversion Report</strong> (.xlsx, .xls)</label>
                            <input type="file" id="conversion_file" name="conversion_file" accept=".xlsx,.xls" required>
                        </div>
                        <div class="form-group">
                            <label for="smart_assist_file"><strong>4. Smart Assist Report</strong> (.xlsx, .xls)</label>
                            <input type="file" id="smart_assist_file" name="smart_assist_file" accept=".xlsx,.xls" required>
                        </div>
                        <div class="form-group">
                            <label for="airpay_day_shift_file"><strong>5a. Day Shift Consolidated</strong> (.xlsx, .xls)</label>
                            <input type="file" id="airpay_day_shift_file" name="day_shift_file" accept=".xlsx,.xls" required>
                        </div>
                        <div class="form-group">
                            <label for="airpay_night_shift_file"><strong>5b. Night Shift Consolidated</strong> (.xlsx, .xls)</label>
                            <input type="file" id="airpay_night_shift_file" name="night_shift_file" accept=".xlsx,.xls" required>
                        </div>
                        <div class="form-group">
                            <label for="airpay_iv_file"><strong>6. IV Consolidate</strong> (.xlsx, .xls)</label>
                            <input type="file" id="airpay_iv_file" name="iv_file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="airpay-all-btn" style="background: #667eea; color: white; padding: 12px 30px; font-size: 16px;">
                            🚀 Process All
                        </button>
                    </form>
                </div>

                {% if airpay_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">{{ airpay_result | safe }}</div>
                </div>
                {% endif %}

                {% if airpay_step1_data and airpay_step1_result and 'error' not in airpay_step1_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 1. AirPay Appointments</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_step1_filename }}
                    </div>
                    <form action="/download_airpay_step1" method="post" id="airpay-step1-download-form">
                        <div class="form-group">
                            <label for="airpay_step1_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_step1_output_filename" name="filename"
                                   placeholder="AirPay Appointments MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-step1-download-btn">💾 Download AirPay Appointments</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_step2_data and airpay_step2_result and 'error' not in airpay_step2_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 2. Appointment Report</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_step2_filename }}
                    </div>
                    <form action="/download_airpay_step2" method="post" id="airpay-step2-download-form">
                        <div class="form-group">
                            <label for="airpay_step2_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_step2_output_filename" name="filename"
                                   placeholder="Appointment Report MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-step2-download-btn">💾 Download Appointment Report</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_step3_data and airpay_step3_result and 'error' not in airpay_step3_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 3. Conversion Report</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_step3_filename }}
                    </div>
                    <form action="/download_airpay_step3" method="post" id="airpay-step3-download-form">
                        <div class="form-group">
                            <label for="airpay_step3_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_step3_output_filename" name="filename"
                                   placeholder="Conversion Report MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-step3-download-btn">💾 Download Conversion Report</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_step4_data and airpay_step4_result and 'error' not in airpay_step4_result.lower() and 'processing complete' in airpay_step4_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 4. Smart Assist Report</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_step4_filename }}
                    </div>
                    <form action="/download_airpay_step4" method="post" id="airpay-step4-download-form">
                        <div class="form-group">
                            <label for="airpay_step4_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_step4_output_filename" name="filename"
                                   placeholder="Smart Assist Report MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-step4-download-btn">💾 Download Smart Assist Report</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_step5_data and airpay_step5_result and 'error' not in airpay_step5_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 5. Day / Night Shift Combined</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_step5_result }}
                    </div>
                    <form action="/download_airpay_step5" method="post" id="airpay-step5-download-form">
                        <div class="form-group">
                            <label for="airpay_step5_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_step5_output_filename" name="filename"
                                   placeholder="Day Night Shift Combined MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-step5-download-btn">💾 Download Combined Day/Night Shift File</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_step6_data and airpay_step6_result and 'error' not in airpay_step6_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 6. IV Consolidate</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_step6_filename }} — {{ airpay_step6_result }}
                    </div>
                    <form action="/download_airpay_step6" method="post" id="airpay-step6-download-form">
                        <div class="form-group">
                            <label for="airpay_step6_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_step6_output_filename" name="filename"
                                   placeholder="IV Consolidate MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-step6-download-btn">💾 Download IV Consolidate</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_eligible_data %}
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>💾 7. Eligible AirPay Appointments</h3>
                    <p style="margin-bottom: 10px;">Pass 1–4 as before. Split sheets: No Insurance, Location Not to Work, Insurance Not to Work. <strong>Duplicates</strong> sheet: repeated Insurance Type + (PMS) Payer + (PMS) Patient ID from <strong>Updated Remark</strong> only (first kept on Updated Remark).</p>
                    <form action="/download_airpay_eligible" method="post" id="airpay-eligible-download-form">
                        <div class="form-group">
                            <label for="airpay_eligible_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_eligible_output_filename" name="filename"
                                   placeholder="Eligible AirPay appointments MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-eligible-download-btn">💾 Download Eligible AirPay Appointments</button>
                    </form>
                </div>
                {% endif %}

                {% if airpay_before_allocation_data and airpay_before_allocation_result and 'error' not in airpay_before_allocation_result.lower() %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 8. Before Allocation</h3>
                    <div class="status-success" style="margin-bottom: 10px;">
                        ✅ {{ airpay_before_allocation_result }}
                    </div>
                    <p style="margin-bottom: 10px; color: #555;">
                        Pass 1: Eligible <strong>Updated Remark</strong> × IV Consolidate;
                        Pass 2: that result × <strong>Day / Night Shift Combined</strong>
                        (same keys/columns). Output keeps all Eligible sheets;
                        Updated Remark is GC-updated then split:
                        <strong>Today</strong> = Remark in NTC / ATS / NTBP / Workable / Pending;
                        <strong>AV</strong> = all other Remarks.
                        On Today/AV: non-blank <strong>Agent Name</strong> → <strong>Agent 1</strong> (then cleared),
                        and <strong>Remark</strong> → <strong>Remark 1</strong> for those rows.
                        On <strong>Today</strong> only: listed <strong>(PMS) Payer</strong> values → Remark <strong>NTC</strong>;
                        Meritain/TruAssure/Physician Mutual/Unum/Always Care/Colonial → Remark <strong>FAX</strong>
                        (skipped if Remark is already NTC or NTBP);
                        listed Skygen payers → Remark <strong>Skygen</strong>;
                        Remark <strong>NTBP</strong> → Agent Name = <strong>Need to Allocate</strong>.
                        Other Eligible sheets unchanged. File name stays <strong>Before Allocation</strong>.
                    </p>
                    <form action="/download_airpay_before_allocation" method="post" id="airpay-before-allocation-download-form">
                        <div class="form-group">
                            <label for="airpay_before_allocation_output_filename">Output filename (optional):</label>
                            <input type="text" id="airpay_before_allocation_output_filename" name="filename"
                                   placeholder="Before Allocation MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="airpay-before-allocation-download-btn">💾 Download Before Allocation</button>
                    </form>
                </div>
                {% endif %}

                <div class="section">
                    <h3>🔄 Reset AirPay Report</h3>
                    <p>Clear all AirPay Report outputs and start fresh.</p>
                    <form action="/reset_airpay" method="post" onsubmit="return confirm('Reset AirPay Report and clear all outputs?');">
                        <button type="submit" class="reset-btn">🗑️ Reset AirPay Report</button>
                    </form>
                </div>
            </div>

            <!-- Tab 2: Conversion Report Formatting -->
            <div id="conversion-tab" class="tab-content {% if active_tab == 'conversion' %}active{% endif %}">
                <div class="section">
                    <h3>📋 Conversion Report Formatting</h3>
                    <p>Upload an Excel file to process and format conversion reports. The file must contain an "Insurance Note" column.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel File</h3>
                    <form action="/upload_conversion" method="post" enctype="multipart/form-data" id="conversion-form">
                        <div class="form-group">
                            <label for="conversion_file">Select Conversion Report Excel File:</label>
                            <input type="file" id="conversion_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="conversion-btn">📤 Upload & Validate File</button>
                    </form>
                    <div class="loading" id="conversion-loading">
                        <div class="spinner"></div>
                        <p>Processing conversion report...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if conversion_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ conversion_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if conversion_filename %}
                <div class="section">
                    <h3>📊 File Status</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ Conversion Report: {{ conversion_filename }}<br>
                            📋 Sheets: {{ conversion_data.keys() | list | length if conversion_data else 0 }}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if conversion_data and conversion_result and 'processing completed successfully' in conversion_result.lower() %}
                <div class="section">
                    <h3>💾 Download Processed File</h3>
                    <form action="/download_conversion" method="post" id="conversion-download-form">
                        <div class="form-group">
                            <label for="conversion_output_filename">Output filename (optional):</label>
                            <input type="text" id="conversion_output_filename" name="filename" 
                                   placeholder="conversion_report_formatted.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="conversion-download-btn">💾 Download Processed File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Conversion Tool</h3>
                    <p>Clear all uploaded files and reset the conversion tool to start fresh.</p>
                    <form action="/reset_conversion" method="post" onsubmit="return confirm('Are you sure you want to reset the conversion tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Conversion Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 3: Insurance Name Formatting -->
            <div id="insurance-tab" class="tab-content {% if active_tab == 'insurance' %}active{% endif %}">
                <div class="section">
                    <h3>🦷 Insurance Name Formatting</h3>
                    <p>Upload an Excel file to automatically format "Dental Primary Ins Carr" column in all sheets. A new formatted column will be created.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel File</h3>
                    <form action="/upload_insurance_formatting" method="post" enctype="multipart/form-data" id="insurance-form">
                        <div class="form-group">
                            <label for="insurance_file">Select Excel File (.xlsx, .xls):</label>
                            <input type="file" id="insurance_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="insurance-btn">📤 Upload & Process File</button>
                    </form>
                    <div class="loading" id="insurance-loading">
                        <div class="spinner"></div>
                        <p>Processing file and formatting columns...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if insurance_formatting_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ insurance_formatting_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if insurance_formatting_filename %}
                <div class="section">
                    <h3>📊 File Status</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ File loaded: {{ insurance_formatting_filename }}<br>
                            📋 Sheets processed: {{ insurance_formatting_data.keys() | list | length if insurance_formatting_data else 0 }}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if insurance_formatting_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ insurance_formatting_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if insurance_formatting_data and insurance_formatting_result and 'processing complete' in insurance_formatting_result.lower() %}
                <div class="section">
                    <h3>💾 Download Formatted File</h3>
                    <form action="/download_insurance_formatting" method="post" id="insurance-download-form">
                        <div class="form-group">
                            <label for="insurance_output_filename">Output filename (optional):</label>
                            <input type="text" id="insurance_output_filename" name="filename" 
                                   placeholder="formatted_insurance_names.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="insurance-download-btn">💾 Download Formatted File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Insurance Formatting Tool</h3>
                    <p>Clear all uploaded files and reset the insurance formatting tool to start fresh.</p>
                    <form action="/reset_insurance_formatting" method="post" onsubmit="return confirm('Are you sure you want to reset the insurance formatting tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Insurance Formatting Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 4: Update Remarks -->
            <div id="remarks-tab" class="tab-content {% if active_tab == 'remarks' %}active{% endif %}">
                <div class="section">
                    <h3>📝 Update Remarks</h3>
                    <p>Upload two Excel files: Appointments file (with Pat ID) and Remarks file (with Patient ID, Remark, and Agent Name). The tool will match Patient IDs and update appointments with remarks.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel Files</h3>
                    <form action="/upload_remarks" method="post" enctype="multipart/form-data" id="remarks-form">
                        <div class="two-column">
                            <div>
                                <h4>Appointments Excel File</h4>
                                <div class="form-group">
                                    <label for="appointments_file">Select Appointments Excel File (must have "Pat ID" column):</label>
                                    <input type="file" id="appointments_file" name="appointments_file" accept=".xlsx,.xls" required>
                                </div>
                                {% if remarks_appointments_filename %}
                                <div class="file-status">
                                    <div class="status-success">
                                        ✅ {{ remarks_appointments_filename }}
                                    </div>
                                </div>
                                {% endif %}
                            </div>
                            
                            <div>
                                <h4>Remarks Excel File</h4>
                                <div class="form-group">
                                    <label for="remarks_file">Select Remarks Excel File (must have "Patient ID", "Remark", and "Agent Name" columns):</label>
                                    <input type="file" id="remarks_file" name="remarks_file" accept=".xlsx,.xls" required>
                                </div>
                                {% if remarks_remarks_filename %}
                                <div class="file-status">
                                    <div class="status-success">
                                        ✅ {{ remarks_remarks_filename }}
                                    </div>
                                </div>
                                {% endif %}
                            </div>
                        </div>
                        <button type="submit" id="remarks-btn">📤 Upload & Process Files</button>
                    </form>
                    <div class="loading" id="remarks-loading">
                        <div class="spinner"></div>
                        <p>Processing files and matching Patient IDs...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if remarks_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ remarks_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if remarks_appointments_data %}
                <div class="section">
                    <h3>📊 Processing Results</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ Total appointments processed: {{ remarks_appointments_data | length }}<br>
                            ✅ Appointments updated with remarks: {{ remarks_updated_count }}<br>
                            {% if remarks_appointments_filename %}
                            📄 Appointments file: {{ remarks_appointments_filename }}<br>
                            {% endif %}
                            {% if remarks_remarks_filename %}
                            📄 Remarks file: {{ remarks_remarks_filename }}
                            {% endif %}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if remarks_appointments_data and remarks_result and 'successfully' in remarks_result.lower() %}
                <div class="section">
                    <h3>💾 Download Updated File</h3>
                    <form action="/download_remarks" method="post" id="remarks-download-form">
                        <div class="form-group">
                            <label for="remarks_output_filename">Output filename (optional):</label>
                            <input type="text" id="remarks_output_filename" name="filename" 
                                   placeholder="appointments_with_remarks.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="remarks-download-btn">💾 Download Updated File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Remarks Tool</h3>
                    <p>Clear all uploaded files and reset the remarks tool to start fresh.</p>
                    <form action="/reset_remarks" method="post" onsubmit="return confirm('Are you sure you want to reset the remarks tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Remarks Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 5: Appointment Report Formatting -->
            <div id="appointment-tab" class="tab-content {% if active_tab == 'appointment' %}active{% endif %}">
                <div class="section">
                    <h3>📅 Appointment Report Formatting</h3>
                    <p>Upload an Appointment Report Excel file to automatically format insurance names in "Dental Primary Ins Carr" and "Dental Secondary Ins Carr" columns.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel File</h3>
                    <form action="/upload_appointment_report" method="post" enctype="multipart/form-data" id="appointment-form">
                        <div class="form-group">
                            <label for="appointment_file">Select Appointment Report Excel File (.xlsx, .xls):</label>
                            <input type="file" id="appointment_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="appointment-btn">📤 Upload & Format File</button>
                    </form>
                    <div class="loading" id="appointment-loading">
                        <div class="spinner"></div>
                        <p>Processing and formatting insurance columns...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if appointment_report_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ appointment_report_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if appointment_report_filename %}
                <div class="section">
                    <h3>📊 File Status</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ File loaded: {{ appointment_report_filename }}<br>
                            📋 Sheets processed: {{ appointment_report_data.keys() | list | length if appointment_report_data else 0 }}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if appointment_report_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ appointment_report_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if appointment_report_data and appointment_report_result and 'error' not in appointment_report_result.lower() %}
                <div class="section">
                    <h3>💾 Download Formatted File</h3>
                    <form action="/download_appointment_report" method="post" id="appointment-download-form">
                        <div class="form-group">
                            <label for="appointment_output_filename">Output filename (optional):</label>
                            <input type="text" id="appointment_output_filename" name="filename" 
                                   placeholder="formatted_appointment_report.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="appointment-download-btn">💾 Download Formatted File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Appointment Report Tool</h3>
                    <p>Clear all uploaded files and reset the appointment report formatting tool to start fresh.</p>
                    <form action="/reset_appointment_report" method="post" onsubmit="return confirm('Are you sure you want to reset the appointment report formatting tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Appointment Report Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 6: Smart Assist Report Formatting -->
            <div id="smartassist-tab" class="tab-content {% if active_tab == 'smartassist' %}active{% endif %}">
                <div class="section">
                    <h3>🤖 Smart Assist Report Formatting</h3>
                    <p>Upload a Smart Assist Report Excel file to automatically format columns to create allocation file </p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel File</h3>
                    <form action="/upload_smart_assist" method="post" enctype="multipart/form-data" id="smartassist-form">
                        <div class="form-group">
                            <label for="smartassist_file">Select Smart Assist Report Excel File (.xlsx, .xls):</label>
                            <input type="file" id="smartassist_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="smartassist-btn">📤 Upload & Format File</button>
                    </form>
                    <div class="loading" id="smartassist-loading">
                        <div class="spinner"></div>
                        <p>Processing and formatting insurance columns...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if smart_assist_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ smart_assist_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if smart_assist_filename %}
                <div class="section">
                    <h3>📊 File Status</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ File loaded: {{ smart_assist_filename }}<br>
                            📋 Sheets processed: {{ smart_assist_data.keys() | list | length if smart_assist_data else 0 }}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if smart_assist_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ smart_assist_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if smart_assist_data and smart_assist_result and 'processing complete' in smart_assist_result.lower() %}
                <div class="section">
                    <h3>💾 Download Formatted File</h3>
                    <form action="/download_smart_assist" method="post" id="smartassist-download-form">
                        <div class="form-group">
                            <label for="smartassist_output_filename">Output filename (optional):</label>
                            <input type="text" id="smartassist_output_filename" name="filename" 
                                   placeholder="formatted_smart_assist_report.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="smartassist-download-btn">💾 Download Formatted File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Smart Assist Report Tool</h3>
                    <p>Clear all uploaded files and reset the smart assist report formatting tool to start fresh.</p>
                    <form action="/reset_smart_assist" method="post" onsubmit="return confirm('Are you sure you want to reset the smart assist report formatting tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Smart Assist Report Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 7: Consolidate Report -->
            <div id="consolidate-tab" class="tab-content {% if active_tab == 'consolidate' %}active{% endif %}">
                <div class="section">
                    <h3>📊 Consolidate Report</h3>
                    <p>Upload two Excel files: Master Consolidate file and Daily Consolidated file to merge and consolidate the data.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel Files</h3>
                    <form action="/upload_consolidate" method="post" enctype="multipart/form-data" id="consolidate-form">
                        <div class="two-column">
                            <div>
                                <h4>Master Consolidate File</h4>
                                <div class="form-group">
                                    <label for="consolidate_master_file">Select Master Consolidate Excel File:</label>
                                    <input type="file" id="consolidate_master_file" name="master_file" accept=".xlsx,.xls" required>
                                </div>
                                {% if consolidate_master_filename %}
                                <div class="file-status">
                                    <div class="status-success">
                                        ✅ {{ consolidate_master_filename }}
                                    </div>
                                </div>
                                {% endif %}
                            </div>
                            
                            <div>
                                <h4>Daily Consolidated File</h4>
                                <div class="form-group">
                                    <label for="consolidate_daily_file">Select Daily Consolidated Excel File:</label>
                                    <input type="file" id="consolidate_daily_file" name="daily_file" accept=".xlsx,.xls" required>
                                </div>
                                {% if consolidate_daily_filename %}
                                <div class="file-status">
                                    <div class="status-success">
                                        ✅ {{ consolidate_daily_filename }}
                                    </div>
                                </div>
                                {% endif %}
                            </div>
                        </div>
                        <button type="submit" id="consolidate-btn">📤 Upload & Consolidate Files</button>
                    </form>
                    <div class="loading" id="consolidate-loading">
                        <div class="spinner"></div>
                        <p>Processing and consolidating files...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if consolidate_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ consolidate_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if consolidate_master_filename %}
                <div class="section">
                    <h3>📊 File Status</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ Master File: {{ consolidate_master_filename }}<br>
                            {% if consolidate_daily_filename %}
                            ✅ Daily File: {{ consolidate_daily_filename }}
                            {% endif %}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if consolidate_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ consolidate_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if consolidate_master_data and consolidate_result and 'consolidation complete' in consolidate_result.lower() %}
                <div class="section">
                    <h3>💾 Download Consolidated File</h3>
                    <form action="/download_consolidate" method="post">
                        <div class="form-group">
                            <label for="consolidate_output_filename">Output filename (optional):</label>
                            <input type="text" id="consolidate_output_filename" name="filename" 
                                   placeholder="consolidated_report.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit">💾 Download Consolidated File</button>
                    </form>
                </div>
                <div class="section">
                    <h3>💾 Download Merged Sheet Only</h3>
                    <p>Downloads just the merged <strong>consolidated</strong> sheet.</p>
                    <form action="/download_consolidate_consolidated_only" method="post">
                        <div class="form-group">
                            <label for="consolidate_only_output_filename">Output filename (optional):</label>
                            <input type="text" id="consolidate_only_output_filename" name="filename" 
                                   placeholder="consolidated_only.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit">💾 Download Consolidated Sheet</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Consolidate Report Tool</h3>
                    <p>Clear all uploaded files and reset the consolidate report tool to start fresh.</p>
                    <form action="/reset_consolidate" method="post" onsubmit="return confirm('Are you sure you want to reset the consolidate report tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Consolidate Report Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 8: Generate Reallocation Data -->
            <div id="reallocation-tab" class="tab-content {% if active_tab == 'reallocation' %}active{% endif %}">
                <div class="section">
                    <h3>♻️ Generate Reallocation Data</h3>
                    <p>Upload a consolidated file and blank allocation file to generate reallocation data.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Upload Excel Files</h3>
                    <form action="/upload_reallocation" method="post" enctype="multipart/form-data" id="reallocation-form">
                        <div class="two-column">
                            <div>
                                <h4>Current Consolidate File</h4>
                                <div class="form-group">
                                    <label for="reallocation_consolidate_file">Select Consolidate Excel File:</label>
                                    <input type="file" id="reallocation_consolidate_file" name="consolidate_file" accept=".xlsx,.xls" {% if not reallocation_consolidate_filename %}required{% endif %}>
                                </div>
                                {% if reallocation_consolidate_filename %}
                                <div class="file-status">
                                    <div class="status-success">
                                        ✅ {{ reallocation_consolidate_filename }}
                                    </div>
                                </div>
                                {% endif %}
                            </div>
                            
                            <div>
                                <h4>Blank Allocation File</h4>
                                <div class="form-group">
                                    <label for="reallocation_blank_file">Select Blank Allocation Excel File:</label>
                                    <input type="file" id="reallocation_blank_file" name="blank_file" accept=".xlsx,.xls" {% if not reallocation_blank_filename %}required{% endif %}>
                                </div>
                                {% if reallocation_blank_filename %}
                                <div class="file-status">
                                    <div class="status-success">
                                        ✅ {{ reallocation_blank_filename }}
                                    </div>
                                </div>
                                {% endif %}
                            </div>
                        </div>
                        <!-- Remark Filter Dropdown -->
                        <div class="form-group" style="margin-top: 12px;">
                            <label for="reallocation_remarks">Filter by Remark (select one or more):</label>
                            <select id="reallocation_remarks" name="remarks_filter" multiple size="6" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;" {% if not (reallocation_available_remarks and reallocation_available_remarks|length > 0) %}disabled{% endif %}>
                                {% if reallocation_available_remarks and reallocation_available_remarks|length > 0 %}
                                    {% for r in reallocation_available_remarks %}
                                    <option value="{{ r }}" {% if reallocation_selected_remarks and r in reallocation_selected_remarks %}selected{% endif %}>{{ r }}</option>
                                    {% endfor %}
                                {% else %}
                                    <option value="" disabled>(Upload the Consolidate file to load remark options)</option>
                                {% endif %}
                            </select>
                            <small>Select at least one remark or a Workable agent to enable generation.</small>
                        </div>

                        <div class="form-group" style="margin-top: 12px;">
                            <label for="reallocation_agents">Filter Workable rows by Agent (select one or more):</label>
                            <select id="reallocation_agents" name="agent_filter" multiple size="6" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;" {% if not (reallocation_available_agents and reallocation_available_agents|length > 0) %}disabled{% endif %}>
                                {% if reallocation_available_agents and reallocation_available_agents|length > 0 %}
                                    {% for a in reallocation_available_agents %}
                                    <option value="{{ a }}" {% if reallocation_selected_agents and a in reallocation_selected_agents %}selected{% endif %}>{{ a }}</option>
                                    {% endfor %}
                                {% else %}
                                    <option value="" disabled>(Upload the Consolidate file to load agent options)</option>
                                {% endif %}
                            </select>
                            <small>Agents apply only to Workable rows (unioned with the remark filter).</small>
                        </div>

                        <button type="submit" id="reallocation-btn" disabled>📤 Generate Reallocation Data</button>
                    </form>
                    <script>
                    (function(){
                        const btn = document.getElementById('reallocation-btn');
                        const consInput = document.getElementById('reallocation_consolidate_file');
                        const blankInput = document.getElementById('reallocation_blank_file');
                        const remarksSel = document.getElementById('reallocation_remarks');
                        const agentsSel = document.getElementById('reallocation_agents');
                        let hasConsAlready = {{ 'true' if reallocation_consolidate_filename else 'false' }};
                        let hasBlankAlready = {{ 'true' if reallocation_blank_filename else 'false' }};
                        function update(){
                            const hasCons = hasConsAlready || (consInput && consInput.files && consInput.files.length > 0);
                            const hasBlank = hasBlankAlready || (blankInput && blankInput.files && blankInput.files.length > 0);
                            let selectedCount = 0;
                            if (remarksSel) {
                                if (typeof remarksSel.selectedOptions !== 'undefined') {
                                    selectedCount = remarksSel.selectedOptions.length;
                                } else {
                                    selectedCount = remarksSel.querySelectorAll('option:checked').length;
                                }
                            }
                            let agentSelected = 0;
                            if (agentsSel) {
                                if (typeof agentsSel.selectedOptions !== 'undefined') {
                                    agentSelected = agentsSel.selectedOptions.length;
                                } else {
                                    agentSelected = agentsSel.querySelectorAll('option:checked').length;
                                }
                            }
                            const hasSelection = (selectedCount > 0) || (agentSelected > 0);
                            if (btn) btn.disabled = !(hasCons && hasBlank && hasSelection);
                        }
                        async function handleConsolidateChange(){
                            update();
                            if (!consInput || !consInput.files || consInput.files.length === 0) return;
                            const fd = new FormData();
                            fd.append('consolidate_file', consInput.files[0]);
                            // Disable remarks select while loading
                            if (remarksSel) {
                                remarksSel.disabled = true;
                                remarksSel.innerHTML = '<option disabled>(Loading remarks...)</option>';
                            }
                            if (agentsSel) {
                                agentsSel.disabled = true;
                                agentsSel.innerHTML = '<option disabled>(Loading agents...)</option>';
                            }
                            if (typeof showProcessingModal === 'function') {
                                showProcessingModal('Loading consolidate file', 'Reading remarks and agent lists from your file…');
                            }
                            try {
                                const resp = await fetch('/load_reallocation_consolidate', { method: 'POST', body: fd });
                                const data = await resp.json();
                                if (!data.ok) throw new Error(data.error || 'Failed to load remarks');
                                // Populate remarks
                                if (remarksSel) {
                                    remarksSel.innerHTML = '';
                                    (data.remarks || []).forEach(r => {
                                        const opt = document.createElement('option');
                                        opt.value = r; opt.textContent = r;
                                        remarksSel.appendChild(opt);
                                    });
                                    remarksSel.disabled = (data.remarks || []).length === 0;
                                }
                                // Populate agents
                                if (agentsSel) {
                                    agentsSel.innerHTML = '';
                                    (data.agents || []).forEach(a => {
                                        const opt = document.createElement('option');
        opt.value = a; opt.textContent = a;
                                        agentsSel.appendChild(opt);
                                    });
                                    agentsSel.disabled = (data.agents || []).length === 0;
                                }
                                hasConsAlready = true;
                                update();
                            } catch (e) {
                                if (remarksSel) {
                                    remarksSel.innerHTML = '<option disabled>(Failed to load remarks)</option>';
                                    remarksSel.disabled = true;
                                }
                                if (agentsSel) {
                                    agentsSel.innerHTML = '<option disabled>(Failed to load agents)</option>';
                                    agentsSel.disabled = true;
                                }
                                alert('Error loading consolidate file: ' + e.message);
                            } finally {
                                if (typeof hideProcessingModal === 'function') {
                                    hideProcessingModal();
                                }
                            }
                        }
                        if (consInput) consInput.addEventListener('change', handleConsolidateChange);
                        if (blankInput) blankInput.addEventListener('change', update);
                        if (remarksSel) remarksSel.addEventListener('change', update);
                        if (agentsSel) agentsSel.addEventListener('change', update);
                        update();
                    })();
                    </script>
                    <div class="loading" id="reallocation-loading">
                        <div class="spinner"></div>
                        <p>Generating reallocation data...</p>
                    </div>
                </div>

                <!-- Status Messages -->
                {% if reallocation_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ reallocation_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- File Status -->
                {% if reallocation_consolidate_filename %}
                <div class="section">
                    <h3>📊 File Status</h3>
                    <div class="file-status">
                        <div class="status-success">
                            ✅ Consolidate File: {{ reallocation_consolidate_filename }}<br>
                            {% if reallocation_blank_filename %}
                            ✅ Blank Allocation File: {{ reallocation_blank_filename }}
                            {% endif %}
                        </div>
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if reallocation_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ reallocation_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if reallocation_merged_data and reallocation_result and 'generation complete' in reallocation_result.lower() %}
                <div class="section">
                    <h3>💾 Download Reallocation File</h3>
                    <form action="/download_reallocation" method="post" id="reallocation-download-form">
                        <div class="form-group">
                            <label for="reallocation_output_filename">Output filename (optional):</label>
                            <input type="text" id="reallocation_output_filename" name="filename" 
                                   value="reallocation_output.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="reallocation-download-btn">💾 Download Reallocation File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Reallocation Tool</h3>
                    <p>Clear all uploaded files and reset the reallocation tool to start fresh.</p>
                    <form action="/reset_reallocation" method="post" onsubmit="return confirm('Are you sure you want to reset the reallocation tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Reallocation Tool</button>
                    </form>
                </div>
            </div>

            <!-- Tab 9: General Comparison -->
            <div id="general-tab" class="tab-content {% if active_tab == 'general' %}active{% endif %}">
                <div class="section">
                    <h3>🧭 General Comparison</h3>
                    <p>Compare a primary file against a main dataset using selected key columns, and update chosen columns in the primary file when matches are found.</p>
                </div>

                <form action="/run_general_comparison" method="post" id="general-comparison-form">
                    <div class="section">
                        <h3>📄 Primary File</h3>
                        <div class="form-group">
                            <label for="gc_primary_file">Upload Primary File:</label>
                            <input type="file" id="gc_primary_file" name="primary_file" accept=".xlsx,.xls">
                        </div>
                        <div class="form-group">
                            <label for="gc_primary_sheet">Select Primary Sheet:</label>
                            <select id="gc_primary_sheet" name="primary_sheet" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;"></select>
                        </div>
                        <div class="form-group">
                            <label for="gc_key_columns">Key Columns (composite allowed):</label>
                            <select id="gc_key_columns" name="gc_key_columns" multiple size="8" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;"></select>
                            <small>Keys are matched after trimming, collapsing whitespace, and lowercasing.</small>
                        </div>
                    </div>

                    <div class="section">
                        <h3>📚 Main Dataset File</h3>
                        <div class="form-group">
                            <label for="gc_main_file">Upload Main Dataset File:</label>
                            <input type="file" id="gc_main_file" name="main_file" accept=".xlsx,.xls">
                        </div>
                        <div class="form-group">
                            <label for="gc_main_sheet">Select Main Dataset Sheet:</label>
                            <select id="gc_main_sheet" name="main_sheet" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;"></select>
                        </div>
                        <div class="form-group">
                            <label for="gc_update_columns">Columns to Update in Primary (from main dataset):</label>
                            <select id="gc_update_columns" name="gc_update_columns" multiple size="8" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;"></select>
                            <small>If a column does not exist in the primary file, it will be added.</small>
                        </div>
                    </div>

                    <div class="section">
                        <button type="submit" id="gc-run-btn" disabled>🚀 Run General Comparison</button>
                    </div>
                </form>

                <script>
                (function(){
                    const runBtn = document.getElementById('gc-run-btn');
                    const primaryInput = document.getElementById('gc_primary_file');
                    const mainInput = document.getElementById('gc_main_file');
                    const primarySheetSel = document.getElementById('gc_primary_sheet');
                    const mainSheetSel = document.getElementById('gc_main_sheet');
                    const keyColsSel = document.getElementById('gc_key_columns');
                    const updateColsSel = document.getElementById('gc_update_columns');

                    let primaryColsBySheet = {};
                    let mainColsBySheet = {};
                    let hasPrimary = false;
                    let hasMain = false;

                    function populateSelect(selectEl, options) {
                        if (!selectEl) return;
                        selectEl.innerHTML = '';
                        (options || []).forEach((optVal) => {
                            const opt = document.createElement('option');
                            opt.value = optVal;
                            opt.textContent = optVal;
                            selectEl.appendChild(opt);
                        });
                    }

                    function updateKeyColumns() {
                        const sheet = primarySheetSel ? primarySheetSel.value : '';
                        const cols = primaryColsBySheet[sheet] || [];
                        populateSelect(keyColsSel, cols);
                    }

                    function updateUpdateColumns() {
                        const sheet = mainSheetSel ? mainSheetSel.value : '';
                        const cols = mainColsBySheet[sheet] || [];
                        populateSelect(updateColsSel, cols);
                    }

                    function updateButton() {
                        const hasPrimarySheet = hasPrimary && primarySheetSel && primarySheetSel.value;
                        const hasMainSheet = hasMain && mainSheetSel && mainSheetSel.value;
                        let keySelected = 0;
                        let updateSelected = 0;
                        if (keyColsSel) {
                            if (typeof keyColsSel.selectedOptions !== 'undefined') {
                                keySelected = keyColsSel.selectedOptions.length;
                            } else {
                                keySelected = keyColsSel.querySelectorAll('option:checked').length;
                            }
                        }
                        if (updateColsSel) {
                            if (typeof updateColsSel.selectedOptions !== 'undefined') {
                                updateSelected = updateColsSel.selectedOptions.length;
                            } else {
                                updateSelected = updateColsSel.querySelectorAll('option:checked').length;
                            }
                        }
                        if (runBtn) runBtn.disabled = !(hasPrimarySheet && hasMainSheet && keySelected > 0 && updateSelected > 0);
                    }

                    async function loadPrimary() {
                        if (!primaryInput || !primaryInput.files || primaryInput.files.length === 0) return;
                        const fd = new FormData();
                        fd.append('primary_file', primaryInput.files[0]);
                        if (typeof showProcessingModal === 'function') {
                            showProcessingModal('Loading primary file', 'Reading sheets and columns from your Excel file…');
                        }
                        try {
                            const resp = await fetch('/load_general_primary', { method: 'POST', body: fd });
                            const data = await resp.json();
                            if (!data.ok) throw new Error(data.error || 'Failed to load primary file');
                            primaryColsBySheet = data.columns || {};
                            populateSelect(primarySheetSel, data.sheets || []);
                            if (primarySheetSel && primarySheetSel.options.length > 0) {
                                primarySheetSel.selectedIndex = 0;
                            }
                            updateKeyColumns();
                            hasPrimary = true;
                            updateButton();
                        } catch (e) {
                            alert('Error loading primary file: ' + e.message);
                            hasPrimary = false;
                            primaryColsBySheet = {};
                            populateSelect(primarySheetSel, []);
                            populateSelect(keyColsSel, []);
                            updateButton();
                        } finally {
                            if (typeof hideProcessingModal === 'function') {
                                hideProcessingModal();
                            }
                        }
                    }

                    async function loadMain() {
                        if (!mainInput || !mainInput.files || mainInput.files.length === 0) return;
                        const fd = new FormData();
                        fd.append('main_file', mainInput.files[0]);
                        if (typeof showProcessingModal === 'function') {
                            showProcessingModal('Loading main dataset', 'Reading sheets and columns from your Excel file…');
                        }
                        try {
                            const resp = await fetch('/load_general_main', { method: 'POST', body: fd });
                            const data = await resp.json();
                            if (!data.ok) throw new Error(data.error || 'Failed to load main dataset');
                            mainColsBySheet = data.columns || {};
                            populateSelect(mainSheetSel, data.sheets || []);
                            if (mainSheetSel && mainSheetSel.options.length > 0) {
                                mainSheetSel.selectedIndex = 0;
                            }
                            updateUpdateColumns();
                            hasMain = true;
                            updateButton();
                        } catch (e) {
                            alert('Error loading main dataset: ' + e.message);
                            hasMain = false;
                            mainColsBySheet = {};
                            populateSelect(mainSheetSel, []);
                            populateSelect(updateColsSel, []);
                            updateButton();
                        } finally {
                            if (typeof hideProcessingModal === 'function') {
                                hideProcessingModal();
                            }
                        }
                    }

                    if (primaryInput) primaryInput.addEventListener('change', loadPrimary);
                    if (mainInput) mainInput.addEventListener('change', loadMain);
                    if (primarySheetSel) primarySheetSel.addEventListener('change', function(){ updateKeyColumns(); updateButton(); });
                    if (mainSheetSel) mainSheetSel.addEventListener('change', function(){ updateUpdateColumns(); updateButton(); });
                    if (keyColsSel) keyColsSel.addEventListener('change', updateButton);
                    if (updateColsSel) updateColsSel.addEventListener('change', updateButton);

                    updateButton();
                })();
                </script>

                <!-- Status Messages -->
                {% if general_comparison_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ general_comparison_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if general_comparison_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ general_comparison_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if general_comparison_updated_data and general_comparison_result %}
                <div class="section">
                    <h3>💾 Download Updated Primary File</h3>
                    <form action="/download_general_comparison" method="post" id="general-download-form">
                        <div class="form-group">
                            <label for="gc_output_filename">Output filename (optional):</label>
                            <input type="text" id="gc_output_filename" name="filename"
                                   value="general_comparison_output.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="general-download-btn">💾 Download Updated File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset General Comparison</h3>
                    <p>Clear uploaded files, selections, and results to start fresh.</p>
                    <form action="/reset_general" method="post" onsubmit="return confirm('Reset General Comparison and clear all uploaded data?');">
                        <button type="submit" class="reset-btn">🗑️ Reset General Comparison</button>
                    </form>
                </div>
            </div>

            <!-- Tab: Remove Duplicates -->
            <div id="removeduplicate-tab" class="tab-content {% if active_tab == 'removeduplicate' %}active{% endif %}">
                <div class="section">
                    <h3>📑 Remove Duplicates</h3>
                    <p>
                        Upload an Excel file, choose one sheet, then select one or more columns.
                        Rows are deduplicated by the combination of those column values.
                        The first matching row is kept on the original sheet; later matches go to a <strong>Duplicates</strong> sheet.
                        Rows with any blank selected-column value are skipped for duplicate detection and stay on the original sheet.
                    </p>
                </div>

                <div class="section">
                    <h3>📁 Step 1: Upload Excel File</h3>
                    <form action="/upload_remove_duplicate" method="post" enctype="multipart/form-data" id="removeduplicate-form">
                        <div class="form-group">
                            <label for="removeduplicate_file">Select Excel File (.xlsx, .xls):</label>
                            <input type="file" id="removeduplicate_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="removeduplicate-upload-btn">📤 Upload File</button>
                    </form>
                    {% if remove_dup_filename %}
                    <div class="status-success" style="margin-top: 10px;">
                        ✅ {{ remove_dup_filename }}<br>
                        📋 {{ remove_dup_data.keys() | list | length if remove_dup_data else 0 }} sheet(s)
                    </div>
                    {% endif %}
                </div>

                {% if remove_dup_data %}
                <div class="section">
                    <h3>📋 Step 2: Select Sheet</h3>
                    <div class="form-group">
                        <label for="removeduplicate_sheet">Select Sheet:</label>
                        <select id="removeduplicate_sheet" name="sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                            <option value="">-- Select a sheet --</option>
                            {% for sheet_name in remove_dup_data.keys() %}
                            <option value="{{ sheet_name }}">{{ sheet_name }}</option>
                            {% endfor %}
                        </select>
                    </div>
                </div>

                <div class="section" id="removeduplicate-columns-section" style="display: none;">
                    <h3>🎯 Step 3: Select Columns (combination key)</h3>
                    <p style="margin-bottom: 10px; color: #666;">
                        Example: Insurance Type + (PMS) Payer + (PMS) Patient ID
                    </p>
                    <form id="removeduplicate-process-form" action="/process_remove_duplicate" method="post">
                        <input type="hidden" id="removeduplicate_process_sheet" name="sheet" value="">
                        <div class="form-group" id="removeduplicate-columns-checkboxes"
                             style="max-height: 280px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 12px;">
                            <div style="color: #666;">Select a sheet to load columns…</div>
                        </div>
                        <button type="submit" id="removeduplicate-process-btn" disabled style="margin-top: 12px;">
                            🔄 Remove Duplicates
                        </button>
                    </form>
                </div>
                {% endif %}

                {% if remove_dup_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">{{ remove_dup_result | safe }}</div>
                </div>
                {% endif %}

                {% if remove_dup_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ remove_dup_output }}
                    </div>
                </div>
                {% endif %}

                {% if remove_dup_processed_data and remove_dup_result and 'successfully' in remove_dup_result.lower() %}
                <div class="section">
                    <h3>💾 Download Result</h3>
                    <form action="/download_remove_duplicate" method="post" id="removeduplicate-download-form">
                        <div class="form-group">
                            <label for="removeduplicate_output_filename">Output filename (optional):</label>
                            <input type="text" id="removeduplicate_output_filename" name="filename"
                                   placeholder="Remove Duplicates MM_DD_YYYY.xlsx"
                                   style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="removeduplicate-download-btn">💾 Download File</button>
                    </form>
                </div>
                {% endif %}

                <div class="section">
                    <h3>🔄 Reset Remove Duplicates</h3>
                    <p>Clear uploaded files and results to start fresh.</p>
                    <form action="/reset_remove_duplicate" method="post"
                          onsubmit="return confirm('Reset Remove Duplicates and clear all uploaded data?');">
                        <button type="submit" class="reset-btn">🗑️ Reset Remove Duplicates</button>
                    </form>
                </div>

                <script>
                (function(){
                    const sheetSel = document.getElementById('removeduplicate_sheet');
                    const colsSection = document.getElementById('removeduplicate-columns-section');
                    const colsBox = document.getElementById('removeduplicate-columns-checkboxes');
                    const processForm = document.getElementById('removeduplicate-process-form');
                    const processSheetInput = document.getElementById('removeduplicate_process_sheet');
                    const processBtn = document.getElementById('removeduplicate-process-btn');

                    function updateProcessButton() {
                        if (!processBtn || !colsBox) return;
                        const checked = colsBox.querySelectorAll('input[name="columns"]:checked');
                        processBtn.disabled = !(sheetSel && sheetSel.value && checked.length > 0);
                    }

                    async function loadColumns() {
                        const sheet = sheetSel ? sheetSel.value : '';
                        if (!sheet) {
                            if (colsSection) colsSection.style.display = 'none';
                            if (processSheetInput) processSheetInput.value = '';
                            updateProcessButton();
                            return;
                        }
                        if (processSheetInput) processSheetInput.value = sheet;
                        if (typeof showProcessingModal === 'function') {
                            showProcessingModal('Loading columns', 'Reading columns for the selected sheet…');
                        }
                        try {
                            const resp = await fetch('/load_remove_duplicate_columns', {
                                method: 'POST',
                                headers: {'Content-Type': 'application/x-www-form-urlencoded'},
                                body: 'sheet=' + encodeURIComponent(sheet)
                            });
                            const data = await resp.json();
                            if (!data.ok) throw new Error(data.error || 'Failed to load columns');
                            if (colsBox) {
                                colsBox.innerHTML = '';
                                (data.columns || []).forEach(function(col, idx) {
                                    const id = 'removeduplicate_col_' + idx;
                                    const label = document.createElement('label');
                                    label.style.display = 'block';
                                    label.style.marginBottom = '6px';
                                    label.style.cursor = 'pointer';
                                    const cb = document.createElement('input');
                                    cb.type = 'checkbox';
                                    cb.name = 'columns';
                                    cb.value = col;
                                    cb.id = id;
                                    cb.addEventListener('change', updateProcessButton);
                                    label.appendChild(cb);
                                    label.appendChild(document.createTextNode(' ' + col));
                                    colsBox.appendChild(label);
                                });
                                if (!(data.columns || []).length) {
                                    colsBox.innerHTML = '<div style="color:#b00020;">No columns found on this sheet.</div>';
                                }
                            }
                            if (colsSection) colsSection.style.display = 'block';
                            updateProcessButton();
                        } catch (e) {
                            alert('Error loading columns: ' + e.message);
                            if (colsSection) colsSection.style.display = 'none';
                        } finally {
                            if (typeof hideProcessingModal === 'function') hideProcessingModal();
                        }
                    }

                    if (sheetSel) {
                        sheetSel.addEventListener('change', loadColumns);
                    }
                    if (processForm) {
                        processForm.addEventListener('submit', function(ev) {
                            const checked = colsBox ? colsBox.querySelectorAll('input[name="columns"]:checked') : [];
                            if (!sheetSel || !sheetSel.value || !checked.length) {
                                ev.preventDefault();
                                alert('Please select a sheet and at least one column.');
                                return;
                            }
                            if (processSheetInput) processSheetInput.value = sheetSel.value;
                            if (typeof showProcessingModal === 'function') {
                                showProcessingModal('Remove Duplicates', 'Finding and moving duplicate rows…');
                            }
                            if (processBtn) processBtn.disabled = true;
                        });
                    }

                    const uploadForm = document.getElementById('removeduplicate-form');
                    if (uploadForm) {
                        uploadForm.addEventListener('submit', function() {
                            if (typeof showProcessingModal === 'function') {
                                showProcessingModal('Uploading', 'Reading Excel file…');
                            }
                            const btn = document.getElementById('removeduplicate-upload-btn');
                            if (btn) btn.disabled = true;
                        });
                    }
                })();
                </script>
            </div>

            <!-- Tab 10: Data Cleanser -->
            <div id="datacleanser-tab" class="tab-content {% if active_tab == 'datacleanser' %}active{% endif %}">
                <div class="section">
                    <h3>🧹 Data Cleanser</h3>
                    <p>Upload an Excel file, select a sheet and column, then choose values to remove. The tool will create a clean sheet and a separate sheet with removed data.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Step 1: Upload Excel File</h3>
                    <form action="/upload_data_cleanser" method="post" enctype="multipart/form-data" id="datacleanser-form">
                        <div class="form-group">
                            <label for="datacleanser_file">Select Excel File (.xlsx, .xls):</label>
                            <input type="file" id="datacleanser_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="datacleanser-upload-btn">📤 Upload File</button>
                    </form>
                    <div class="loading" id="datacleanser-upload-loading">
                        <div class="spinner"></div>
                        <p>Processing file...</p>
                    </div>
                    {% if data_cleanser_filename %}
                    <div class="status-success" style="margin-top: 10px;">
                        ✅ {{ data_cleanser_filename }}<br>
                        📋 {{ data_cleanser_data.keys() | list | length if data_cleanser_data else 0 }} sheet(s)
                    </div>
                    {% endif %}
                </div>

                <!-- Sheet and Column Selection -->
                {% if data_cleanser_data %}
                <div class="section">
                    <h3>📋 Step 2: Select Sheet and Column</h3>
                    <form id="datacleanser-select-form">
                        <div class="form-group">
                            <label for="datacleanser_sheet">Select Sheet:</label>
                            <select id="datacleanser_sheet" name="sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                <option value="">-- Select a sheet --</option>
                                {% for sheet_name in data_cleanser_data.keys() %}
                                <option value="{{ sheet_name }}">{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        <div class="form-group">
                            <label for="datacleanser_column">Select Column:</label>
                            <select id="datacleanser_column" name="column" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;" disabled>
                                <option value="">-- Select a sheet first --</option>
                            </select>
                        </div>
                    </form>
                </div>

                <!-- Value Selection -->
                <div class="section" id="datacleanser-values-section" style="display: none;">
                    <h3>🎯 Step 3: Select Values to Remove</h3>
                    <form id="datacleanser-process-form" action="/process_data_cleanser" method="post">
                        <input type="hidden" id="datacleanser_process_sheet" name="sheet" value="">
                        <input type="hidden" id="datacleanser_process_column" name="column" value="">
                        <div class="form-group">
                            <label for="datacleanser_values">Select Values to Remove (multi-select):</label>
                            <select id="datacleanser_values" name="values" multiple size="10" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                <option value="" disabled>Loading values...</option>
                            </select>
                            <small>Hold Ctrl/Cmd to select multiple values</small>
                        </div>
                        <div class="form-group">
                            <label for="datacleanser_removed_sheet_name">Removed Data Sheet Name:</label>
                            <input type="text" id="datacleanser_removed_sheet_name" name="removed_sheet_name" value="Removed Data" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="datacleanser-process-btn" disabled>🔄 Process & Clean Data</button>
                    </form>
                    <div class="loading" id="datacleanser-process-loading">
                        <div class="spinner"></div>
                        <p>Processing data...</p>
                    </div>
                </div>
                {% endif %}

                <!-- Status Messages -->
                {% if data_cleanser_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ data_cleanser_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if data_cleanser_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ data_cleanser_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if data_cleanser_processed_data and data_cleanser_result and 'successfully' in data_cleanser_result.lower() %}
                <div class="section">
                    <h3>💾 Download Cleaned File</h3>
                    <form action="/download_data_cleanser" method="post" id="datacleanser-download-form">
                        <div class="form-group">
                            <label for="datacleanser_output_filename">Output filename (optional):</label>
                            <input type="text" id="datacleanser_output_filename" name="filename" 
                                   placeholder="cleaned_data.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="datacleanser-download-btn">💾 Download Cleaned File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Data Cleanser</h3>
                    <p>Clear all uploaded files and reset the data cleanser tool to start fresh.</p>
                    <form action="/reset_data_cleanser" method="post" onsubmit="return confirm('Are you sure you want to reset the data cleanser tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Data Cleanser</button>
                    </form>
                </div>

                <script>
                (function(){
                    const sheetSel = document.getElementById('datacleanser_sheet');
                    const columnSel = document.getElementById('datacleanser_column');
                    const valuesSel = document.getElementById('datacleanser_values');
                    const valuesSection = document.getElementById('datacleanser-values-section');
                    const processBtn = document.getElementById('datacleanser-process-btn');
                    const processSheetInput = document.getElementById('datacleanser_process_sheet');
                    const processColumnInput = document.getElementById('datacleanser_process_column');
                    
                    let columnsBySheet = {};
                    
                    async function loadColumns() {
                        const sheet = sheetSel ? sheetSel.value : '';
                        if (!sheet) {
                            if (columnSel) {
                                columnSel.innerHTML = '<option value="">-- Select a sheet first --</option>';
                                columnSel.disabled = true;
                            }
                            if (valuesSection) valuesSection.style.display = 'none';
                            return;
                        }
                        
                        if (typeof showProcessingModal === 'function') {
                            showProcessingModal('Loading columns', 'Reading column list for the selected sheet…');
                        }
                        try {
                            const resp = await fetch('/load_data_cleanser_columns', {
                                method: 'POST',
                                headers: {'Content-Type': 'application/x-www-form-urlencoded'},
                                body: 'sheet=' + encodeURIComponent(sheet)
                            });
                            const data = await resp.json();
                            if (!data.ok) throw new Error(data.error || 'Failed to load columns');
                            
                            columnsBySheet[sheet] = data.columns || [];
                            if (columnSel) {
                                columnSel.innerHTML = '';
                                (data.columns || []).forEach(col => {
                                    const opt = document.createElement('option');
                                    opt.value = col;
                                    opt.textContent = col;
                                    columnSel.appendChild(opt);
                                });
                                columnSel.disabled = false;
                            }
                        } catch (e) {
                            alert('Error loading columns: ' + e.message);
                            if (columnSel) columnSel.disabled = true;
                        } finally {
                            if (typeof hideProcessingModal === 'function') {
                                hideProcessingModal();
                            }
                        }
                    }
                    
                    async function loadValues() {
                        const sheet = sheetSel ? sheetSel.value : '';
                        const column = columnSel ? columnSel.value : '';
                        if (!sheet || !column) {
                            if (valuesSection) valuesSection.style.display = 'none';
                            return;
                        }
                        
                        if (typeof showProcessingModal === 'function') {
                            showProcessingModal('Loading values', 'Gathering unique values from the selected column…');
                        }
                        try {
                            const resp = await fetch('/load_data_cleanser_values', {
                                method: 'POST',
                                headers: {'Content-Type': 'application/x-www-form-urlencoded'},
                                body: 'sheet=' + encodeURIComponent(sheet) + '&column=' + encodeURIComponent(column)
                            });
                            const data = await resp.json();
                            if (!data.ok) throw new Error(data.error || 'Failed to load values');
                            
                            if (valuesSel) {
                                valuesSel.innerHTML = '';
                                (data.values || []).forEach(val => {
                                    const opt = document.createElement('option');
                                    opt.value = val;
                                    opt.textContent = val;
                                    valuesSel.appendChild(opt);
                                });
                            }
                            
                            if (processSheetInput) processSheetInput.value = sheet;
                            if (processColumnInput) processColumnInput.value = column;
                            if (valuesSection) valuesSection.style.display = 'block';
                            updateProcessButton();
                        } catch (e) {
                            alert('Error loading values: ' + e.message);
                            if (valuesSection) valuesSection.style.display = 'none';
                        } finally {
                            if (typeof hideProcessingModal === 'function') {
                                hideProcessingModal();
                            }
                        }
                    }
                    
                    function updateProcessButton() {
                        if (!processBtn || !valuesSel) return;
                        let selectedCount = 0;
                        if (typeof valuesSel.selectedOptions !== 'undefined') {
                            selectedCount = valuesSel.selectedOptions.length;
                        } else {
                            selectedCount = valuesSel.querySelectorAll('option:checked').length;
                        }
                        processBtn.disabled = selectedCount === 0;
                    }
                    
                    if (sheetSel) sheetSel.addEventListener('change', function(){ loadColumns(); });
                    if (columnSel) columnSel.addEventListener('change', function(){ loadValues(); });
                    if (valuesSel) valuesSel.addEventListener('change', updateProcessButton);
                })();
                </script>
            </div>

            <!-- Tab 11: Agent & Remark Transfer -->
            <div id="agentremarktransfer-tab" class="tab-content {% if active_tab == 'agentremarktransfer' %}active{% endif %}">
                <div class="section">
                    <h3>🔄 Agent & Remark Transfer</h3>
                    <p>Upload an Excel file, select a sheet, and transfer Agent Name values (excluding "Need to allocate" and "Not to work") to Agent 1 column, and copy Remark values to Remark 1 column.</p>
                </div>

                <!-- File Upload Section -->
                <div class="section">
                    <h3>📁 Step 1: Upload Excel File</h3>
                    <form action="/upload_agent_remark_transfer" method="post" enctype="multipart/form-data" id="agentremarktransfer-form">
                        <div class="form-group">
                            <label for="agentremarktransfer_file">Select Excel File (.xlsx, .xls):</label>
                            <input type="file" id="agentremarktransfer_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="agentremarktransfer-upload-btn">📤 Upload File</button>
                    </form>
                    <div class="loading" id="agentremarktransfer-upload-loading">
                        <div class="spinner"></div>
                        <p>Processing file...</p>
                    </div>
                    {% if agent_remark_transfer_filename %}
                    <div class="status-success" style="margin-top: 10px;">
                        ✅ {{ agent_remark_transfer_filename }}<br>
                        📋 {{ agent_remark_transfer_data.keys() | list | length if agent_remark_transfer_data else 0 }} sheet(s)
                    </div>
                    {% endif %}
                </div>

                <!-- Sheet Selection and Process -->
                {% if agent_remark_transfer_data %}
                <div class="section">
                    <h3>📋 Step 2: Select Sheet and Process</h3>
                    <form action="/process_agent_remark_transfer" method="post" id="agentremarktransfer-process-form">
                        <div class="form-group">
                            <label for="agentremarktransfer_sheet">Select Sheet:</label>
                            <select id="agentremarktransfer_sheet" name="sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                <option value="">-- Select a sheet --</option>
                                {% for sheet_name in agent_remark_transfer_data.keys() %}
                                <option value="{{ sheet_name }}">{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        <div class="form-group">
                            <label>Step 3: Select Office Name values (checkboxes) to mark <code>OON 20%</code> = <code>YES</code>:</label>
                            <div id="agentremarktransfer_office_values" style="max-height: 220px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 10px; background: #fff;">
                                <div style="color: #666; font-size: 0.9em;">Select a sheet to load Office Name values.</div>
                            </div>
                        </div>
                        <button type="submit" id="agentremarktransfer-process-btn">🔄 Process & Transfer Data</button>
                    </form>
                    <div class="loading" id="agentremarktransfer-process-loading">
                        <div class="spinner"></div>
                        <p>Processing data...</p>
                    </div>
                </div>
                <script>
                (function(){
                    const sheetSel = document.getElementById('agentremarktransfer_sheet');
                    const officeWrap = document.getElementById('agentremarktransfer_office_values');
                    if (!sheetSel || !officeWrap) return;

                    async function loadOfficeValues() {
                        const sheet = sheetSel.value || '';
                        officeWrap.innerHTML = '';
                        if (!sheet) {
                            officeWrap.innerHTML = '<div style="color:#666; font-size:0.9em;">Select a sheet to load Office Name values.</div>';
                            return;
                        }
                        try {
                            const resp = await fetch('/load_agent_remark_transfer_office_values', {
                                method: 'POST',
                                headers: {'Content-Type': 'application/x-www-form-urlencoded'},
                                body: 'sheet=' + encodeURIComponent(sheet)
                            });
                            const data = await resp.json();
                            if (!data.ok) throw new Error(data.error || 'Failed to load office values');
                            const values = data.values || [];
                            if (!values.length) {
                                officeWrap.innerHTML = '<div style="color:#666; font-size:0.9em;">No Office Name values found.</div>';
                                return;
                            }
                            values.forEach((val, idx) => {
                                const row = document.createElement('label');
                                row.style.display = 'flex';
                                row.style.alignItems = 'center';
                                row.style.gap = '8px';
                                row.style.padding = '2px 0';

                                const cb = document.createElement('input');
                                cb.type = 'checkbox';
                                cb.name = 'office_values';
                                cb.value = val;
                                cb.id = `agentremarktransfer_office_${idx}`;

                                const txt = document.createElement('span');
                                txt.textContent = val;

                                row.appendChild(cb);
                                row.appendChild(txt);
                                officeWrap.appendChild(row);
                            });
                        } catch (e) {
                            // Keep UI usable even if values fail to load.
                            officeWrap.innerHTML = '<div style="color:#b00020; font-size:0.9em;">Unable to load office values.</div>';
                        }
                    }

                    sheetSel.addEventListener('change', loadOfficeValues);
                    if (sheetSel.value) loadOfficeValues();
                })();
                </script>
                {% endif %}

                <!-- Status Messages -->
                {% if agent_remark_transfer_result %}
                <div class="section">
                    <h3>📢 Processing Status</h3>
                    <div class="status-message">
                        {{ agent_remark_transfer_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- Processing Output -->
                {% if agent_remark_transfer_output %}
                <div class="section">
                    <h3>📝 Processing Output</h3>
                    <div class="output" style="background: #1e1e1e; color: #f8f8f2; padding: 20px; border-radius: 8px; white-space: pre-wrap; font-family: 'Courier New', monospace; max-height: 500px; overflow-y: auto; border: 1px solid #333; font-size: 14px;">
                        {{ agent_remark_transfer_output }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if agent_remark_transfer_processed_data and agent_remark_transfer_result and 'successfully' in agent_remark_transfer_result.lower() %}
                <div class="section">
                    <h3>💾 Download Processed File</h3>
                    <form action="/download_agent_remark_transfer" method="post" id="agentremarktransfer-download-form">
                        <div class="form-group">
                            <label for="agentremarktransfer_output_filename">Output filename (optional):</label>
                            <input type="text" id="agentremarktransfer_output_filename" name="filename" 
                                   placeholder="agent_remark_transferred.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="agentremarktransfer-download-btn">💾 Download Processed File</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Agent & Remark Transfer</h3>
                    <p>Clear all uploaded files and reset the agent & remark transfer tool to start fresh.</p>
                    <form action="/reset_agent_remark_transfer" method="post" onsubmit="return confirm('Are you sure you want to reset the agent & remark transfer tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Agent & Remark Transfer</button>
                    </form>
                </div>
            </div>

            <!-- Tab 12: EV Allocation report -->
            <div id="evallocation-tab" class="tab-content {% if active_tab == 'evallocation' %}active{% endif %}">
                <div class="section">
                    <h3>📋 EV Allocation report</h3>
                    <p><strong>Step 1:</strong> Upload multiple files (CSV or Excel). Each file is identified by its filename (rules: if filename contains X → use that format).<br>
                    <strong>Step 2:</strong> Generate the output file. Each input file is formatted and mapped to the output columns below.</p>
                </div>

                <!-- Output columns reference -->
                <div class="section" style="background: #f0f4ff; border: 1px solid #667eea;">
                    <h3>📄 Output file columns</h3>
                    <p style="margin-bottom: 10px;">The generated file will contain these columns (in order). You will provide how to map each input file's columns to these.</p>
                    <div style="display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr)); gap: 6px; font-size: 0.9em;">
                        {% for col in ev_allocation_output_columns %}
                        <span style="background: white; padding: 4px 8px; border-radius: 4px; border: 1px solid #ddd;">{{ col }}</span>
                        {% endfor %}
                    </div>
                </div>

                <!-- Step 1: Multiple file upload -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Step 1: Upload multiple files</h3>
                    <p style="margin-bottom: 15px;">Select one or more files: <strong>CSV</strong> (.csv) or <strong>Excel</strong> (.xlsx, .xls). Each file is identified by its filename.</p>
                    <form action="/upload_ev_allocation" method="post" enctype="multipart/form-data" id="evallocation-upload-form">
                        <div class="form-group">
                            <label for="ev_allocation_files">Select files (multiple allowed):</label>
                            <input type="file" id="ev_allocation_files" name="files" accept=".csv,.xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="evallocation-upload-btn">📤 Upload files</button>
                    </form>
                    <div class="loading" id="evallocation-upload-loading">
                        <div class="spinner"></div>
                        <p>Processing uploaded files...</p>
                    </div>
                    {% if ev_allocation_files and ev_allocation_files|length > 0 %}
                    <div class="status-success" style="margin-top: 15px;">
                        <strong>Uploaded {{ ev_allocation_files | length }} file(s):</strong><br>
                        {% for fname, finfo in ev_allocation_files.items() %}
                        ✅ {{ fname }} ({{ finfo.data.keys() | list | length }} sheet(s))<br>
                        {% endfor %}
                    </div>
                    {% endif %}
                </div>

                <!-- Step 2: Generate output -->
                <div class="section" style="border: 2px solid {% if ev_allocation_files and ev_allocation_files|length > 0 %}#28a745{% else %}#ffc107{% endif %}; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: {% if ev_allocation_files and ev_allocation_files|length > 0 %}#f0fff4{% else %}#fffbf0{% endif %};">
                    <h3>📄 Step 2: Generate output file</h3>
                    <p style="margin-bottom: 15px;">After uploading files, click below to produce the final output. File identification by name and output format will be applied once you provide the rules.</p>
                    {% if ev_allocation_files and ev_allocation_files|length > 0 %}
                    <form action="/process_ev_allocation" method="post" id="evallocation-process-form">
                        <button type="submit" id="evallocation-process-btn">🚀 Generate output file</button>
                    </form>
                    <div class="loading" id="evallocation-process-loading">
                        <div class="spinner"></div>
                        <p>Generating EV Allocation report...</p>
                    </div>
                    {% else %}
                    <div class="status-info">⏳ Upload at least one file in Step 1 first.</div>
                    {% endif %}
                </div>

                <!-- Status Messages -->
                {% if ev_allocation_result %}
                <div class="section">
                    <h3>📢 Processing status</h3>
                    <div class="status-message">
                        {{ ev_allocation_result | safe }}
                    </div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if ev_allocation_has_output %}
                <div class="section">
                    <h3>💾 Download output file</h3>
                    <form action="/download_ev_allocation" method="post" id="evallocation-download-form">
                        <div class="form-group">
                            <label for="ev_allocation_output_filename">Output filename (optional):</label>
                            <input type="text" id="ev_allocation_output_filename" name="filename" 
                                   placeholder="ev_allocation_report.xlsx" value="{{ ev_allocation_output_filename or 'ev_allocation_report.xlsx' }}" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="evallocation-download-btn">💾 Download output file</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset EV Allocation tool</h3>
                    <p>Clear all uploaded files and generated output to start fresh.</p>
                    <form action="/reset_ev_allocation" method="post" onsubmit="return confirm('Are you sure you want to reset the EV Allocation tool? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset EV Allocation</button>
                    </form>
                </div>
            </div>

            <!-- Tab 13: Dental BV Report -->
            <div id="dentalbv-tab" class="tab-content {% if active_tab == 'dentalbv' %}active{% endif %}">
                <div class="section">
                    <h3>🦷 Dental BV Report</h3>
                    <p>3-step process: each step uploads files, processes them, and stores the output. The final report combines all steps into one file.</p>
                </div>

                <!-- Output columns reference -->
                <div class="section" style="background: #f0f4ff; border: 1px solid #667eea;">
                    <h3>📄 Output file columns</h3>
                    <div style="display: grid; grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); gap: 6px; font-size: 0.9em;">
                        {% for col in dental_bv_output_columns %}
                        <span style="background: white; padding: 4px 8px; border-radius: 4px; border: 1px solid #ddd;">{{ col }}</span>
                        {% endfor %}
                    </div>
                </div>

                <!-- Step 1 -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Step 1: Upload files</h3>
                    <p style="margin-bottom: 10px;">Upload files with <strong>"Stovall"</strong> (reads <em>Today</em> sheet), <strong>"Suri"</strong> (reads <em>Sheet1</em>), and/or <strong>"Orandi"</strong> (reads <em>Sheet1</em>) in the filename. Only these file types are accepted.</p>
                    <form action="/upload_dental_bv_step1" method="post" enctype="multipart/form-data" id="dentalbv-step1-upload-form">
                        <div class="form-group">
                            <label for="dental_bv_step1_files">Select files (multiple allowed):</label>
                            <input type="file" id="dental_bv_step1_files" name="files" accept=".csv,.xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="dentalbv-step1-upload-btn">📤 Upload & Process Step 1</button>
                    </form>
                    <div class="loading" id="dentalbv-step1-loading">
                        <div class="spinner"></div>
                        <p>Processing Step 1 files...</p>
                    </div>
                    {% if dental_bv_result_step1 %}
                    <div class="status-message" style="margin-top: 15px;">{{ dental_bv_result_step1 | safe }}</div>
                    {% endif %}
                    {% if dental_bv_has_step1_output %}
                    <form action="/download_dental_bv_step" method="post" id="dentalbv-download-step1-form" style="margin-top: 10px;">
                        <input type="hidden" name="step" value="1">
                        <div class="form-group">
                            <label for="dental_bv_step1_dl_filename">Output filename (optional):</label>
                            <input type="text" id="dental_bv_step1_dl_filename" name="filename" placeholder="dental_bv_step1_output.xlsx" style="width: 100%; max-width: 420px; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="dentalbv-download-step1-btn">💾 Download Step 1 output</button>
                    </form>
                    {% endif %}
                </div>

                <!-- Step 2 -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Step 2: Upload files (Today vs Previous Day + Yesterday)</h3>
                    <p style="margin-bottom: 10px;">Upload files with <strong>"Today"</strong>, <strong>"Previous Day"</strong>, and optionally <strong>"Yesterday"</strong> in the filename. New rows from Today (not in Previous Day) are included. From Yesterday, rows where Remark is not "updated" are included.</p>
                    <form action="/upload_dental_bv_step2" method="post" enctype="multipart/form-data" id="dentalbv-step2-upload-form">
                        <div class="form-group">
                            <label for="dental_bv_step2_files">Select files (Today + Previous Day + Yesterday):</label>
                            <input type="file" id="dental_bv_step2_files" name="files" accept=".csv,.xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="dentalbv-step2-upload-btn">📤 Upload & Process Step 2</button>
                    </form>
                    <div class="loading" id="dentalbv-step2-loading">
                        <div class="spinner"></div>
                        <p>Processing Step 2 files...</p>
                    </div>
                    {% if dental_bv_result_step2 %}
                    <div class="status-message" style="margin-top: 15px;">{{ dental_bv_result_step2 | safe }}</div>
                    {% endif %}
                    {% if dental_bv_has_step2_output %}
                    <form action="/download_dental_bv_step" method="post" id="dentalbv-download-step2-form" style="margin-top: 10px;">
                        <input type="hidden" name="step" value="2">
                        <div class="form-group">
                            <label for="dental_bv_step2_dl_filename">Output filename (optional):</label>
                            <input type="text" id="dental_bv_step2_dl_filename" name="filename" placeholder="dental_bv_step2_output.xlsx" style="width: 100%; max-width: 420px; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="dentalbv-download-step2-btn">💾 Download Step 2 output</button>
                    </form>
                    {% endif %}
                </div>

                <!-- Step 3 -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Step 3: Upload files (Raw Smilelink vs Smilelink Consolidated)</h3>
                    <p style="margin-bottom: 10px;">Upload files with <strong>"Raw Smilelink"</strong> and <strong>"Smilelink Consolidated"</strong> in the filename. The <strong>Raw Smilelink</strong> Excel file uses the <em>first sheet</em> (any sheet name). Matches on Patient Name, Insurance, Policy ID where the consolidated Date is older than 350 days are included.</p>
                    <form action="/upload_dental_bv_step3" method="post" enctype="multipart/form-data" id="dentalbv-step3-upload-form">
                        <div class="form-group">
                            <label for="dental_bv_step3_files">Select files (Raw Smilelink + Smilelink Consolidated):</label>
                            <input type="file" id="dental_bv_step3_files" name="files" accept=".csv,.xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="dentalbv-step3-upload-btn">📤 Upload & Process Step 3</button>
                    </form>
                    <div class="loading" id="dentalbv-step3-loading">
                        <div class="spinner"></div>
                        <p>Processing Step 3 files...</p>
                    </div>
                    {% if dental_bv_result_step3 %}
                    <div class="status-message" style="margin-top: 15px;">{{ dental_bv_result_step3 | safe }}</div>
                    {% endif %}
                    {% if dental_bv_has_step3_output %}
                    <form action="/download_dental_bv_step" method="post" id="dentalbv-download-step3-form" style="margin-top: 10px;">
                        <input type="hidden" name="step" value="3">
                        <div class="form-group">
                            <label for="dental_bv_step3_dl_filename">Output filename (optional):</label>
                            <input type="text" id="dental_bv_step3_dl_filename" name="filename" placeholder="dental_bv_step3_output.xlsx" style="width: 100%; max-width: 420px; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="dentalbv-download-step3-btn">💾 Download Step 3 output</button>
                    </form>
                    {% endif %}
                </div>

                <!-- Final combined download -->
                {% if dental_bv_has_final_output %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 Download final Dental BV Report</h3>
                    <p>Combined output from all completed steps.</p>
                    <form action="/download_dental_bv_final" method="post" id="dentalbv-download-final-form">
                        <div class="form-group">
                            <label for="dental_bv_final_dl_filename">Output filename (optional):</label>
                            <input type="text" id="dental_bv_final_dl_filename" name="filename" placeholder="dental_bv_report.xlsx" style="width: 100%; max-width: 420px; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="dentalbv-download-final-btn">💾 Download final report</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Dental BV Report</h3>
                    <p>Clear all steps' data and start fresh.</p>
                    <form action="/reset_dental_bv" method="post" onsubmit="return confirm('Are you sure you want to reset the Dental BV Report? This will clear all uploaded files and data.')">
                        <button type="submit" class="reset-btn">🗑️ Reset Dental BV Report</button>
                    </form>
                </div>
            </div>

            <!-- Tab 14: Agent Productivity Tracker -->
            <div id="agentproductivity-tab" class="tab-content {% if active_tab == 'agentproductivity' %}active{% endif %}">
                <div class="section">
                    <h3>📊 Agent Productivity Tracker</h3>
                    <p>Upload a file, select a sheet, choose remark values, and calculate agent productivity based on working days.</p>
                </div>

                <!-- Step 1: Upload file -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Step 1: Upload file</h3>
                    <form action="/upload_apt" method="post" enctype="multipart/form-data" id="apt-upload-form">
                        <div class="form-group">
                            <label for="apt_file">Select file (Excel):</label>
                            <input type="file" id="apt_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="apt-upload-btn">📤 Upload file</button>
                    </form>
                    <div class="loading" id="apt-upload-loading">
                        <div class="spinner"></div>
                        <p>Uploading file...</p>
                    </div>
                    {% if apt_filename %}
                    <div class="status-success" style="margin-top: 15px;">
                        ✅ Uploaded: <strong>{{ apt_filename }}</strong>
                    </div>
                    {% endif %}
                </div>

                {% if apt_data %}
                <!-- Step 2: Select sheet and columns -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📄 Step 2: Select sheet & configure columns</h3>
                    <form action="/apt_select_sheet" method="post" id="apt-sheet-form">
                        <div class="form-group">
                            <label for="apt_sheet">Choose a sheet:</label>
                            <select id="apt_sheet" name="sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                <option value="">-- Select sheet --</option>
                                {% for sheet_name in apt_data.keys() %}
                                <option value="{{ sheet_name }}" {% if apt_selected_sheet == sheet_name %}selected{% endif %}>{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        {% if apt_sheet_columns %}
                        <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 15px; margin-top: 15px;">
                            <div class="form-group">
                                <label for="apt_agent_col"><strong>Agent/Auditor column:</strong></label>
                                <select id="apt_agent_col" name="agent_col" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                    <option value="">-- Select column --</option>
                                    {% for col in apt_sheet_columns %}
                                    <option value="{{ col }}" {% if apt_agent_col == col %}selected{% endif %}>{{ col }}</option>
                                    {% endfor %}
                                </select>
                            </div>
                            <div class="form-group">
                                <label for="apt_date_col"><strong>Date column:</strong></label>
                                <select id="apt_date_col" name="date_col" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                    <option value="">-- Select column --</option>
                                    {% for col in apt_sheet_columns %}
                                    <option value="{{ col }}" {% if apt_date_col == col %}selected{% endif %}>{{ col }}</option>
                                    {% endfor %}
                                </select>
                            </div>
                        </div>
                        {% endif %}
                        <button type="submit" id="apt-sheet-btn" style="margin-top: 10px;">📋 Load columns & remark values</button>
                    </form>
                </div>
                {% endif %}

                {% if apt_remark_values %}
                <!-- Step 3: Select remark values -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>🏷️ Step 3: Select remark values & calculate</h3>
                    <p style="margin-bottom: 5px;">Using: <strong>Agent/Auditor</strong> = {{ apt_agent_col }}, <strong>Date</strong> = {{ apt_date_col }}</p>
                    <p style="margin-bottom: 10px;">Select one or more remark values to calculate productivity for:</p>
                    <form action="/process_apt" method="post" id="apt-process-form">
                        <div class="form-group" style="max-height: 250px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 10px; background: white;">
                            <label style="display: block; margin-bottom: 8px; cursor: pointer;">
                                <input type="checkbox" id="apt-select-all" onclick="toggleAllAptRemarks(this)"> <strong>Select All</strong>
                            </label>
                            <hr style="margin: 5px 0;">
                            {% for remark in apt_remark_values %}
                            <label style="display: block; margin-bottom: 5px; cursor: pointer;">
                                <input type="checkbox" name="remarks" value="{{ remark }}" class="apt-remark-cb"> {{ remark }}
                            </label>
                            {% endfor %}
                        </div>
                        <button type="submit" id="apt-process-btn" style="margin-top: 10px;">🚀 Calculate Productivity</button>
                    </form>
                    <div class="loading" id="apt-process-loading">
                        <div class="spinner"></div>
                        <p>Calculating agent productivity...</p>
                    </div>
                </div>
                {% endif %}

                <!-- Status Messages -->
                {% if apt_result %}
                <div class="section">
                    <h3>📢 Result</h3>
                    <div class="status-message">{{ apt_result | safe }}</div>
                </div>
                {% endif %}

                <!-- Download Section -->
                {% if apt_has_output %}
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>💾 Download Productivity Report</h3>
                    <form action="/download_apt" method="post" id="apt-download-form">
                        <div class="form-group">
                            <label for="apt_output_filename">Output filename (optional):</label>
                            <input type="text" id="apt_output_filename" name="filename"
                                   placeholder="agent_productivity_report.xlsx" style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="apt-download-btn">💾 Download Productivity Report</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset Agent Productivity Tracker</h3>
                    <p>Clear all data and start fresh.</p>
                    <form action="/reset_apt" method="post" onsubmit="return confirm('Are you sure you want to reset?')">
                        <button type="submit" class="reset-btn">🗑️ Reset</button>
                    </form>
                </div>
            </div>

            <!-- Tab: NH Allocation Report -->
            <div id="nhallocation-tab" class="tab-content {% if active_tab == 'nhallocation' %}active{% endif %}">
                <div class="section">
                    <h3>🏥 NH Allocation Report</h3>
                    <p>Step 1: Upload file, select sheet, and choose remark values to exclude. Step 2: Upload second file to merge.</p>
                </div>

                <!-- Step 1: Upload first file -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📁 Step 1: Upload first file</h3>
                    <form action="/upload_nh" method="post" enctype="multipart/form-data" id="nh-upload-form">
                        <div class="form-group">
                            <label for="nh_file">Select Excel file (.xlsx, .xls):</label>
                            <input type="file" id="nh_file" name="file" accept=".xlsx,.xls" required>
                        </div>
                        <button type="submit" id="nh-upload-btn">📤 Upload File</button>
                    </form>
                </div>

                {% if nh_data %}
                <!-- Step 1b: Select sheet and remark values -->
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>📄 Step 1b: Select sheet & remark values to exclude</h3>
                    <form action="/nh_select_sheet" method="post" id="nh-sheet-form">
                        <div class="form-group">
                            <label for="nh_sheet">Choose a sheet:</label>
                            <select id="nh_sheet" name="sheet" required style="width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                                <option value="">-- Select sheet --</option>
                                {% for sheet_name in nh_data.keys() %}
                                <option value="{{ sheet_name }}" {% if nh_selected_sheet == sheet_name %}selected{% endif %}>{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        <button type="submit" id="nh-sheet-btn">📋 Load sheet</button>
                    </form>
                </div>
                {% endif %}

                {% if nh_remark_values %}
                <div class="section" style="border: 2px solid #667eea; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f8f9ff;">
                    <h3>🏷️ Select remark values to EXCLUDE</h3>
                    <p style="margin-bottom: 10px;">Rows matching these remark values will be <strong>removed</strong> from the first file before merging.</p>
                    <form action="/nh_filter_remarks" method="post" id="nh-remark-form">
                        <div class="form-group" style="max-height: 250px; overflow-y: auto; border: 1px solid #ddd; border-radius: 4px; padding: 10px; background: white;">
                            <label style="display: block; margin-bottom: 8px; cursor: pointer;">
                                <input type="checkbox" id="nh-select-all" onclick="toggleAllNhRemarks(this)"> <strong>Select All</strong>
                            </label>
                            <hr style="margin: 5px 0;">
                            {% for remark in nh_remark_values %}
                            <label style="display: block; margin-bottom: 5px; cursor: pointer;">
                                <input type="checkbox" name="remarks" value="{{ remark }}" class="nh-remark-cb"> {{ remark }}
                            </label>
                            {% endfor %}
                        </div>
                        <button type="submit" id="nh-remark-exclude-btn" style="margin-top: 10px;">🚫 Exclude selected & proceed</button>
                    </form>
                </div>
                {% endif %}

                {% if nh_filtered_df is not none %}
                <!-- Step 2a: Upload one or more files -->
                <div class="section" style="border: 2px solid #28a745; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #f0fff4;">
                    <h3>📁 Step 2: Upload file(s)</h3>
                    <p style="margin-bottom: 10px;">First file filtered: <strong>{{ nh_filtered_df|length }}</strong> rows remaining. Upload one or more Excel files; then choose which sheet to merge from each file.</p>
                    <form action="/nh_upload_file2" method="post" enctype="multipart/form-data" id="nh-upload2-form">
                        <div class="form-group">
                            <label for="nh_file2">Select one or more Excel files (.xlsx, .xls):</label>
                            <input type="file" id="nh_file2" name="file" accept=".xlsx,.xls" multiple required>
                        </div>
                        <button type="submit" id="nh-upload2-btn">📤 Upload files</button>
                    </form>
                </div>
                {% endif %}

                {% if nh_filtered_df is not none and nh_step2_files %}
                <!-- Step 2b: Select sheet to merge for each file -->
                <div class="section" style="border: 2px solid #17a2b8; border-radius: 8px; padding: 20px; margin-bottom: 20px; background: #e8f7fa;">
                    <h3>📋 Select sheet to merge for each file</h3>
                    <p style="margin-bottom: 15px;">Choose which sheet from each file should be included in the merge.</p>
                    <form action="/nh_merge_step2_sheets" method="post" id="nh-sheet-select-form">
                        {% for item in nh_step2_files %}
                        <div class="form-group" style="margin-bottom: 15px;">
                            <label for="nh_sheet_{{ loop.index0 }}"><strong>{{ item.filename }}</strong></label>
                            <select id="nh_sheet_{{ loop.index0 }}" name="sheet_{{ loop.index0 }}" required style="width: 100%; max-width: 300px; padding: 8px; border: 1px solid #ddd; border-radius: 4px; margin-left: 8px;">
                                {% for sheet_name in item.sheet_names %}
                                <option value="{{ sheet_name }}" {% if sheet_name == item.default_sheet %}selected{% endif %}>{{ sheet_name }}</option>
                                {% endfor %}
                            </select>
                        </div>
                        {% endfor %}
                        <button type="submit" id="nh-merge-btn">🔄 Merge with Step 1</button>
                    </form>
                </div>
                {% endif %}

                {% if nh_result %}
                <div class="section">
                    <div class="result-card {% if '❌' in nh_result %}error{% endif %}">
                        {{ nh_result | safe }}
                    </div>
                </div>
                {% endif %}

                {% if nh_output %}
                <div class="section">
                    <h3>📥 Download NH Allocation Report</h3>
                    <form action="/download_nh" method="post" id="nh-download-form">
                        <div class="form-group">
                            <label for="nh_dl_filename">Output filename (optional):</label>
                            <input type="text" id="nh_dl_filename" name="filename" placeholder="nh_allocation_report.xlsx" style="width: 100%; max-width: 420px; padding: 8px; border: 1px solid #ddd; border-radius: 4px;">
                        </div>
                        <button type="submit" id="nh-download-btn">📥 Download NH Allocation report</button>
                    </form>
                </div>
                {% endif %}

                <!-- Reset Section -->
                <div class="section">
                    <h3>🔄 Reset NH Allocation Report</h3>
                    <p>Clear all data and start fresh.</p>
                    <form action="/reset_nh" method="post" onsubmit="return confirm('Are you sure you want to reset?')">
                        <button type="submit" class="reset-btn">🗑️ Reset</button>
                    </form>
                </div>
            </div>

            </div> <!-- End content -->

            <!-- Footer -->
            <div class="footer">
                <p>© 2026 Excel Automation Tools | Built with ❤️ for efficiency</p>
            </div>
        </div> <!-- End main-content -->
    </div> <!-- End app-container -->

    <script>
        // Toast notification functions
        function showToast(message, isError = false) {
            const toast = document.getElementById('toast');
            const toastMessage = document.getElementById('toast-message');
            toastMessage.textContent = message;
            toast.className = 'toast' + (isError ? ' error' : '') + ' show';
            setTimeout(hideToast, 5000);
        }
        
        function hideToast() {
            const toast = document.getElementById('toast');
            toast.classList.remove('show');
        }
        
        // Processing modal functions
        function showProcessingModal(title = 'Processing', message = 'Please wait while we process your request') {
            const overlay = document.getElementById('processing-modal-overlay');
            const titleEl = document.getElementById('processing-title');
            const messageEl = document.getElementById('processing-message');
            
            titleEl.textContent = title;
            messageEl.innerHTML = message + '<span class="processing-dots">...</span>';
            overlay.classList.add('show');
            
            // Prevent body scroll when modal is open
            document.body.style.overflow = 'hidden';
        }
        
        function hideProcessingModal() {
            const overlay = document.getElementById('processing-modal-overlay');
            overlay.classList.remove('show');
            
            // Restore body scroll
            document.body.style.overflow = '';
        }

        // Persist/restore page scroll position across form actions.
        const SCROLL_STATE_KEY = 'comparison_tool_scroll_state_v1';
        const TAB_SCROLL_KEY = 'comparison_tool_tab_scroll_v1';

        function getCurrentTabName() {
            const active = document.querySelector('.tab-content.active');
            if (!active || !active.id) return '';
            return active.id.replace(/-tab$/, '');
        }

        function saveScrollState() {
            try {
                const state = {
                    y: window.scrollY || window.pageYOffset || 0,
                    tab: getCurrentTabName(),
                    path: window.location.pathname,
                    ts: Date.now(),
                };
                sessionStorage.setItem(SCROLL_STATE_KEY, JSON.stringify(state));
            } catch (e) { /* ignore */ }
        }

        function restoreScrollState() {
            try {
                const raw = sessionStorage.getItem(SCROLL_STATE_KEY);
                if (!raw) return;
                const state = JSON.parse(raw);
                if (!state || state.path !== window.location.pathname) return;

                const urlTab = new URLSearchParams(window.location.search).get('tab') || '';
                if (state.tab && urlTab && state.tab !== urlTab) return;
                const y = Number(state.y || 0);
                if (!Number.isFinite(y) || y < 0) return;

                requestAnimationFrame(() => {
                    requestAnimationFrame(() => {
                        window.scrollTo(0, y);
                    });
                });
            } catch (e) { /* ignore */ }
        }

        function readTabScrollMap() {
            try {
                const raw = sessionStorage.getItem(TAB_SCROLL_KEY);
                if (!raw) return {};
                const obj = JSON.parse(raw);
                return obj && typeof obj === 'object' ? obj : {};
            } catch (e) {
                return {};
            }
        }

        function saveCurrentTabScroll() {
            const tab = getCurrentTabName();
            if (!tab) return;
            const map = readTabScrollMap();
            map[tab] = window.scrollY || window.pageYOffset || 0;
            try {
                sessionStorage.setItem(TAB_SCROLL_KEY, JSON.stringify(map));
            } catch (e) { /* ignore */ }
        }

        function restoreTabScroll(tabName) {
            if (!tabName) return;
            const map = readTabScrollMap();
            const y = Number(map[tabName] || 0);
            if (!Number.isFinite(y) || y < 0) return;
            requestAnimationFrame(() => window.scrollTo(0, y));
        }

        /** POST form as fetch, show processing modal, trigger file download, then go to tab (server clears session). */
        async function submitDownloadFormAsBlob(form, opts) {
            const o = opts || {};
            const btn = o.buttonId ? document.getElementById(o.buttonId) : null;
            showProcessingModal(
                o.title || 'Preparing download',
                o.message || 'Building your file. Please wait…'
            );
            if (btn) btn.disabled = true;
            try {
                const fd = new FormData(form);
                const resp = await fetch(form.action, { method: 'POST', body: fd });
                const ct = (resp.headers.get('Content-Type') || '').toLowerCase();
                if (!resp.ok) {
                    let msg = 'Download could not start (' + resp.status + ').';
                    if (ct.includes('application/json')) {
                        try {
                            const j = await resp.json();
                            if (j.error) msg = j.error;
                        } catch (e0) { /* ignore */ }
                    } else {
                        try {
                            const t = await resp.text();
                            if (t) msg = t.slice(0, 300);
                        } catch (e1) { /* ignore */ }
                    }
                    alert(msg);
                    return;
                }
                const blob = await resp.blob();
                let fname = o.defaultFilename || 'download.xlsx';
                const disp = resp.headers.get('Content-Disposition');
                if (disp) {
                    const dlow = disp.toLowerCase();
                    let raw = '';
                    let ix = dlow.indexOf("filename*=");
                    if (ix >= 0) {
                        raw = disp.slice(ix + 10).trim();
                        const u8 = raw.toLowerCase().indexOf("utf-8''");
                        if (u8 >= 0) raw = raw.slice(u8 + 7);
                    } else {
                        ix = dlow.indexOf('filename=');
                        if (ix >= 0) raw = disp.slice(ix + 9).trim();
                    }
                    if (raw) {
                        fname = raw.split(';')[0].trim().replace(/^["']|["']$/g, '');
                        try { fname = decodeURIComponent(fname); } catch (e2) { /* keep */ }
                    }
                }
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = fname;
                document.body.appendChild(a);
                a.click();
                a.remove();
                URL.revokeObjectURL(url);
                hideProcessingModal();
                if (o.redirectTab) {
                    window.location.assign('/comparison?tab=' + o.redirectTab);
                }
            } catch (err) {
                alert('Download failed: ' + (err && err.message ? err.message : String(err)));
            } finally {
                hideProcessingModal();
                if (btn) btn.disabled = false;
            }
        }
        
        // Toggle sidebar on mobile
        function toggleSidebar() {
            const sidebar = document.getElementById('sidebar');
            sidebar.classList.toggle('active');
        }
        
        // Tab switching function
        function switchTab(tabName, skipUrlUpdate = false) {
            if (!tabName) return;
            saveCurrentTabScroll();
            
            // Hide all tab contents
            document.querySelectorAll('.tab-content').forEach(content => {
                content.classList.remove('active');
            });
            
            // Remove active class from all menu items
            document.querySelectorAll('.menu-item').forEach(item => {
                item.classList.remove('active');
            });
            
            // Show selected tab content
            const tabContent = document.getElementById(tabName + '-tab');
            if (tabContent) {
                tabContent.classList.add('active');
            }
            
            // Add active class to menu item
            const menuItems = document.querySelectorAll('.menu-item');
            menuItems.forEach(item => {
                const itemText = item.textContent.toLowerCase();
                if ((tabName === 'comparison' && itemText.includes('comparison tool') && !itemText.includes('general')) ||
                    (tabName === 'conversion' && itemText.includes('conversion')) ||
                    (tabName === 'insurance' && itemText.includes('insurance')) ||
                    (tabName === 'remarks' && itemText.includes('remarks')) ||
                    (tabName === 'appointment' && itemText.includes('appointment') && !itemText.includes('airpay')) ||
                    (tabName === 'smartassist' && itemText.includes('smart assist')) ||
                    (tabName === 'consolidate' && itemText.includes('consolidate')) ||
                    (tabName === 'reallocation' && itemText.includes('reallocation')) ||
                    (tabName === 'masterallocationbuilder' && itemText.includes('master allocation builder')) ||
                    (tabName === 'airpay' && itemText.includes('airpay')) ||
                    (tabName === 'general' && itemText.includes('general comparison')) ||
                    (tabName === 'removeduplicate' && itemText.includes('remove duplicate')) ||
                    (tabName === 'datacleanser' && itemText.includes('data cleanser')) ||
                    (tabName === 'agentremarktransfer' && itemText.includes('agent') && itemText.includes('remark')) ||
                    (tabName === 'evallocation' && itemText.includes('ev allocation')) ||
                    (tabName === 'dentalbv' && itemText.includes('dental bv')) ||
                    (tabName === 'agentproductivity' && itemText.includes('agent productivity')) ||
                    (tabName === 'nhallocation' && itemText.includes('nh allocation'))) {
                    item.classList.add('active');
                }
            });
            
            // Update page title and description
            const pageTitles = {
                'comparison': '🔄 Comparison Tool',
                'conversion': '📋 Conversion Report Formatting',
                'insurance': '🦷 Insurance Name Formatting',
                'remarks': '📝 Update Remarks',
                'appointment': '📅 Appointment Report Formatting',
                'smartassist': '🤖 Smart Assist Report Formatting',
                'consolidate': '📊 Consolidate Report',
                'reallocation': '♻️ Generate Reallocation Data',
                'masterallocationbuilder': '🧱 Master Allocation Builder',
                'airpay': '✈️ AirPay Report',
                'general': '🧭 General Comparison',
                'removeduplicate': '📑 Remove Duplicates',
                'datacleanser': '🧹 Data Cleanser',
                'agentremarktransfer': '🔄 Agent & Remark Transfer',
                'evallocation': '📋 EV Allocation report',
                'dentalbv': '🦷 Dental BV Report',
                'agentproductivity': '📊 Agent Productivity Tracker',
                'nhallocation': '🏥 NH Allocation Report'
            };
            
            const pageDescriptions = {
                'comparison': 'Compare Patient IDs and add insurance columns',
                'conversion': 'Format and process conversion reports',
                'insurance': 'Standardize insurance carrier names',
                'remarks': 'Add remarks to appointments',
                'appointment': 'Format appointment report insurance columns',
                'smartassist': 'Format smart assist report insurance columns',
                'consolidate': 'Consolidate master and daily report files',
                'reallocation': 'Generate reallocation data from consolidate file',
                'masterallocationbuilder': 'Build Work Done file from uploaded files with sheet/date filtering',
                'airpay': 'Upload all four labeled files and process them in one click',
                'general': 'Compare two files and update primary rows on match',
                'removeduplicate': 'Remove duplicate rows by selected column combination',
                'datacleanser': 'Remove selected values from a column and create clean/removed sheets',
                'agentremarktransfer': 'Transfer Agent Name to Agent 1 and Remark to Remark 1',
                'evallocation': 'Upload multiple files (identified by name), then generate output file',
                'dentalbv': '3-step process to generate Dental BV report',
                'agentproductivity': 'Calculate agent productivity based on remark values and working days',
                'nhallocation': 'Upload two files, filter remarks, and merge into NH allocation report'
            };
            
            document.getElementById('page-title').textContent = pageTitles[tabName] || pageTitles['comparison'];
            document.getElementById('page-description').textContent = pageDescriptions[tabName] || pageDescriptions['comparison'];
            
            // Close sidebar on mobile
            if (window.innerWidth <= 968) {
                document.getElementById('sidebar').classList.remove('active');
            }
            
            // Update URL
            if (!skipUrlUpdate) {
                const newUrl = window.location.pathname + '?tab=' + tabName;
                window.history.pushState({path: newUrl}, '', newUrl);
            }

            // Restore the last known scroll for this tab/menu.
            restoreTabScroll(tabName);
        }
        // Form submission with processing modal
        const mergeFile1Form = document.getElementById('merge-file1-form');
        if (mergeFile1Form) {
            mergeFile1Form.addEventListener('submit', function() {
                showProcessingModal('Uploading File 1', 'Processing File 1...');
                const btn = document.getElementById('merge-file1-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mergeFile2Form = document.getElementById('merge-file2-form');
        if (mergeFile2Form) {
            mergeFile2Form.addEventListener('submit', function() {
                showProcessingModal('Uploading File 2', 'Processing File 2...');
                const btn = document.getElementById('merge-file2-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mergeForm = document.getElementById('merge-form');
        if (mergeForm) {
            mergeForm.addEventListener('submit', function() {
                showProcessingModal('Merging Files', 'Matching columns and merging data from both files...');
                const btn = document.getElementById('merge-btn');
                if (btn) btn.disabled = true;
            });
        }

        const rawForm = document.getElementById('raw-form');
        if (rawForm) {
            rawForm.addEventListener('submit', function() {
                showProcessingModal('Uploading Appointment Report', 'Processing your Appointment Report file');
                const btn = document.getElementById('raw-btn');
                if (btn) btn.disabled = true;
            });
        }

        const previousForm = document.getElementById('previous-form');
        if (previousForm) {
            previousForm.addEventListener('submit', function() {
                showProcessingModal('Uploading Smart Assist File', 'Processing your Smart Assist file');
                const btn = document.getElementById('previous-btn');
                if (btn) btn.disabled = true;
            });
        }

        const compareForm = document.getElementById('compare-form');
        if (compareForm) {
            compareForm.addEventListener('submit', function() {
                showProcessingModal('Comparing Files', 'Matching Patient IDs and updating insurance columns');
                const btn = document.getElementById('compare-btn');
                if (btn) btn.disabled = true;
            });
        }

        // Conversion form submission
        const conversionForm = document.getElementById('conversion-form');
        if (conversionForm) {
            conversionForm.addEventListener('submit', function() {
                showProcessingModal('Processing Conversion Report', 'Validating and formatting conversion report');
                document.getElementById('conversion-btn').disabled = true;
            });
        }

        // Insurance formatting form submission
        const insuranceForm = document.getElementById('insurance-form');
        if (insuranceForm) {
            insuranceForm.addEventListener('submit', function() {
                showProcessingModal('Formatting Insurance Names', 'Processing file and formatting insurance columns');
                document.getElementById('insurance-btn').disabled = true;
            });
        }

        // Remarks form submission
        const remarksForm = document.getElementById('remarks-form');
        if (remarksForm) {
            remarksForm.addEventListener('submit', function() {
                showProcessingModal('Processing Files', 'Matching Patient IDs and updating appointments with remarks');
                document.getElementById('remarks-btn').disabled = true;
            });
        }

        // Appointment report form submission
        const appointmentForm = document.getElementById('appointment-form');
        if (appointmentForm) {
            appointmentForm.addEventListener('submit', function() {
                showProcessingModal('Formatting Insurance Columns', 'Processing file and formatting insurance names');
                document.getElementById('appointment-btn').disabled = true;
            });
        }

        // AirPay Report — Process All (includes Day/Night Step 5 combine)
        const airpayAllForm = document.getElementById('airpay-all-form');
        if (airpayAllForm) {
            airpayAllForm.addEventListener('submit', function() {
                showProcessingModal('AirPay Report', 'Processing all files (including Day/Night combine). Please wait…');
                const btn = document.getElementById('airpay-all-btn');
                if (btn) btn.disabled = true;
            });
        }
        const airpayStep5DownloadForm = document.getElementById('airpay-step5-download-form');
        if (airpayStep5DownloadForm) {
            airpayStep5DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayStep5DownloadForm, {
                    buttonId: 'airpay-step5-download-btn',
                    title: 'Preparing download',
                    message: 'Building combined Day/Night Shift Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'Day Night Shift Combined.xlsx',
                });
            });
        }
        const airpayStep6DownloadForm = document.getElementById('airpay-step6-download-form');
        if (airpayStep6DownloadForm) {
            airpayStep6DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayStep6DownloadForm, {
                    buttonId: 'airpay-step6-download-btn',
                    title: 'Preparing download',
                    message: 'Building IV Consolidate Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'IV Consolidate.xlsx',
                });
            });
        }
        const airpayBeforeAllocationDownloadForm = document.getElementById('airpay-before-allocation-download-form');
        if (airpayBeforeAllocationDownloadForm) {
            airpayBeforeAllocationDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayBeforeAllocationDownloadForm, {
                    buttonId: 'airpay-before-allocation-download-btn',
                    title: 'Preparing download',
                    message: 'Building Before Allocation Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'Before Allocation.xlsx',
                });
            });
        }
        const airpayStep1DownloadForm = document.getElementById('airpay-step1-download-form');
        if (airpayStep1DownloadForm) {
            airpayStep1DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayStep1DownloadForm, {
                    buttonId: 'airpay-step1-download-btn',
                    title: 'Preparing download',
                    message: 'Building AirPay Appointments Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'AirPay Appointments.xlsx',
                });
            });
        }
        const airpayStep2DownloadForm = document.getElementById('airpay-step2-download-form');
        if (airpayStep2DownloadForm) {
            airpayStep2DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayStep2DownloadForm, {
                    buttonId: 'airpay-step2-download-btn',
                    title: 'Preparing download',
                    message: 'Building Appointment Report Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'Appointment Report.xlsx',
                });
            });
        }
        const airpayStep3DownloadForm = document.getElementById('airpay-step3-download-form');
        if (airpayStep3DownloadForm) {
            airpayStep3DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayStep3DownloadForm, {
                    buttonId: 'airpay-step3-download-btn',
                    title: 'Preparing download',
                    message: 'Building Conversion Report Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'Conversion Report.xlsx',
                });
            });
        }
        const airpayStep4DownloadForm = document.getElementById('airpay-step4-download-form');
        if (airpayStep4DownloadForm) {
            airpayStep4DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayStep4DownloadForm, {
                    buttonId: 'airpay-step4-download-btn',
                    title: 'Preparing download',
                    message: 'Building Smart Assist Report Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'Smart Assist Report.xlsx',
                });
            });
        }
        const airpayEligibleDownloadForm = document.getElementById('airpay-eligible-download-form');
        if (airpayEligibleDownloadForm) {
            airpayEligibleDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(airpayEligibleDownloadForm, {
                    buttonId: 'airpay-eligible-download-btn',
                    title: 'Preparing download',
                    message: 'Building Eligible AirPay appointments Excel. Please wait…',
                    redirectTab: 'airpay',
                    defaultFilename: 'Eligible AirPay appointments.xlsx',
                });
            });
        }

        // Appointment report download (fetch + modal; same pattern as conversion / smart assist)
        const appointmentDownloadForm = document.getElementById('appointment-download-form');
        if (appointmentDownloadForm) {
            appointmentDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(appointmentDownloadForm, {
                    buttonId: 'appointment-download-btn',
                    title: 'Preparing download',
                    message: 'Building your formatted Excel file. Please wait…',
                    redirectTab: 'appointment',
                    defaultFilename: 'formatted_appointment_report.xlsx',
                });
            });
        }

        const conversionDownloadForm = document.getElementById('conversion-download-form');
        if (conversionDownloadForm) {
            conversionDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(conversionDownloadForm, {
                    buttonId: 'conversion-download-btn',
                    title: 'Preparing download',
                    message: 'Building your processed conversion report. Please wait…',
                    redirectTab: 'conversion',
                    defaultFilename: 'conversion_report_formatted.xlsx',
                });
            });
        }

        const smartassistDownloadForm = document.getElementById('smartassist-download-form');
        if (smartassistDownloadForm) {
            smartassistDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(smartassistDownloadForm, {
                    buttonId: 'smartassist-download-btn',
                    title: 'Preparing download',
                    message: 'Building your formatted Smart Assist file. Please wait…',
                    redirectTab: 'smartassist',
                    defaultFilename: 'formatted_smart_assist_report.xlsx',
                });
            });
        }

        const comparisonDownloadForm = document.getElementById('comparison-download-form');
        if (comparisonDownloadForm) {
            comparisonDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                const localDateInput = document.getElementById('comparison_local_date');
                if (localDateInput) {
                    const now = new Date();
                    const mm = String(now.getMonth() + 1).padStart(2, '0');
                    const dd = String(now.getDate()).padStart(2, '0');
                    const yyyy = String(now.getFullYear());
                    localDateInput.value = `${mm}/${dd}/${yyyy}`;
                }
                void submitDownloadFormAsBlob(comparisonDownloadForm, {
                    buttonId: 'comparison-download-btn',
                    title: 'Preparing download',
                    message: 'Building your comparison result Excel file. Please wait…',
                    redirectTab: 'comparison',
                    defaultFilename: 'comparison_result.xlsx',
                });
            });
        }

        const reallocationDownloadForm = document.getElementById('reallocation-download-form');
        if (reallocationDownloadForm) {
            reallocationDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(reallocationDownloadForm, {
                    buttonId: 'reallocation-download-btn',
                    title: 'Preparing download',
                    message: 'Building your reallocation Excel file. Please wait…',
                    redirectTab: 'reallocation',
                    defaultFilename: 'reallocation_output.xlsx',
                });
            });
        }

        const generalDownloadForm = document.getElementById('general-download-form');
        if (generalDownloadForm) {
            generalDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(generalDownloadForm, {
                    buttonId: 'general-download-btn',
                    title: 'Preparing download',
                    message: 'Building your updated primary workbook. Please wait…',
                    redirectTab: 'general',
                    defaultFilename: 'general_comparison_output.xlsx',
                });
            });
        }

        const removeduplicateDownloadForm = document.getElementById('removeduplicate-download-form');
        if (removeduplicateDownloadForm) {
            removeduplicateDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(removeduplicateDownloadForm, {
                    buttonId: 'removeduplicate-download-btn',
                    title: 'Preparing download',
                    message: 'Building Remove Duplicates Excel file. Please wait…',
                    redirectTab: 'removeduplicate',
                    defaultFilename: 'Remove Duplicates.xlsx',
                });
            });
        }

        const datacleanserDownloadForm = document.getElementById('datacleanser-download-form');
        if (datacleanserDownloadForm) {
            datacleanserDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(datacleanserDownloadForm, {
                    buttonId: 'datacleanser-download-btn',
                    title: 'Preparing download',
                    message: 'Building your cleaned Excel file. Please wait…',
                    redirectTab: 'datacleanser',
                    defaultFilename: 'cleaned_data.xlsx',
                });
            });
        }

        const agentremarktransferDownloadForm = document.getElementById('agentremarktransfer-download-form');
        if (agentremarktransferDownloadForm) {
            agentremarktransferDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(agentremarktransferDownloadForm, {
                    buttonId: 'agentremarktransfer-download-btn',
                    title: 'Preparing download',
                    message: 'Building your Agent & Remark transfer workbook. Please wait…',
                    redirectTab: 'agentremarktransfer',
                    defaultFilename: 'agent_remark_transferred.xlsx',
                });
            });
        }

        const remarksDownloadForm = document.getElementById('remarks-download-form');
        if (remarksDownloadForm) {
            remarksDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(remarksDownloadForm, {
                    buttonId: 'remarks-download-btn',
                    title: 'Preparing download',
                    message: 'Building your appointments file with remarks. Please wait…',
                    redirectTab: 'remarks',
                    defaultFilename: 'appointments_with_remarks.xlsx',
                });
            });
        }

        const insuranceDownloadForm = document.getElementById('insurance-download-form');
        if (insuranceDownloadForm) {
            insuranceDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(insuranceDownloadForm, {
                    buttonId: 'insurance-download-btn',
                    title: 'Preparing download',
                    message: 'Building your formatted insurance workbook. Please wait…',
                    redirectTab: 'insurance',
                    defaultFilename: 'formatted_insurance_names.xlsx',
                });
            });
        }

        // Smart assist form submission
        const smartAssistForm = document.getElementById('smartassist-form');
        if (smartAssistForm) {
            smartAssistForm.addEventListener('submit', function() {
                showProcessingModal('Formatting Insurance Columns', 'Processing file and formatting insurance names');
                document.getElementById('smartassist-btn').disabled = true;
            });
        }

        // Consolidate report form submission
        const consolidateForm = document.getElementById('consolidate-form');
        if (consolidateForm) {
            consolidateForm.addEventListener('submit', function() {
                showProcessingModal('Consolidating Files', 'Merging master and daily consolidated files');
                document.getElementById('consolidate-btn').disabled = true;
            });
        }

        // Reallocation form submission
        const reallocationForm = document.getElementById('reallocation-form');
        if (reallocationForm) {
            reallocationForm.addEventListener('submit', function() {
                showProcessingModal('Generating Reallocation Data', 'Processing consolidate and blank allocation files');
                document.getElementById('reallocation-btn').disabled = true;
            });
        }

        // General comparison form submission
        const generalComparisonForm = document.getElementById('general-comparison-form');
        if (generalComparisonForm) {
            generalComparisonForm.addEventListener('submit', function() {
                showProcessingModal('Running General Comparison', 'Matching keys and updating primary rows');
                const btn = document.getElementById('gc-run-btn');
                if (btn) btn.disabled = true;
            });
        }

        // Data cleanser form submission
        const dataCleanserForm = document.getElementById('datacleanser-form');
        if (dataCleanserForm) {
            dataCleanserForm.addEventListener('submit', function() {
                showProcessingModal('Uploading File', 'Processing Excel file...');
                const btn = document.getElementById('datacleanser-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const dataCleanserProcessForm = document.getElementById('datacleanser-process-form');
        if (dataCleanserProcessForm) {
            dataCleanserProcessForm.addEventListener('submit', function() {
                showProcessingModal('Processing Data', 'Removing selected values and creating clean/removed sheets...');
                const btn = document.getElementById('datacleanser-process-btn');
                if (btn) btn.disabled = true;
            });
        }

        // Agent & Remark Transfer form submission
        const agentRemarkTransferForm = document.getElementById('agentremarktransfer-form');
        if (agentRemarkTransferForm) {
            agentRemarkTransferForm.addEventListener('submit', function() {
                showProcessingModal('Uploading File', 'Processing Excel file...');
                const btn = document.getElementById('agentremarktransfer-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const agentRemarkTransferProcessForm = document.getElementById('agentremarktransfer-process-form');
        if (agentRemarkTransferProcessForm) {
            agentRemarkTransferProcessForm.addEventListener('submit', function() {
                showProcessingModal('Processing Data', 'Transferring Agent Name to Agent 1 and Remark to Remark 1...');
                const btn = document.getElementById('agentremarktransfer-process-btn');
                if (btn) btn.disabled = true;
            });
        }

        // EV Allocation form submissions
        const evAllocationUploadForm = document.getElementById('evallocation-upload-form');
        if (evAllocationUploadForm) {
            evAllocationUploadForm.addEventListener('submit', function() {
                showProcessingModal('Uploading files', 'Processing multiple files for EV Allocation...');
                const btn = document.getElementById('evallocation-upload-btn');
                if (btn) btn.disabled = true;
            });
        }
        const evAllocationProcessForm = document.getElementById('evallocation-process-form');
        if (evAllocationProcessForm) {
            evAllocationProcessForm.addEventListener('submit', function() {
                showProcessingModal('Generating output', 'Building EV Allocation report...');
                const btn = document.getElementById('evallocation-process-btn');
                if (btn) btn.disabled = true;
            });
        }

        const evallocationDownloadForm = document.getElementById('evallocation-download-form');
        if (evallocationDownloadForm) {
            evallocationDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(evallocationDownloadForm, {
                    buttonId: 'evallocation-download-btn',
                    title: 'Preparing download',
                    message: 'Building your EV Allocation workbook. Please wait…',
                    redirectTab: 'evallocation',
                    defaultFilename: 'ev_allocation_report.xlsx',
                });
            });
        }

        const dentalBvStep1Form = document.getElementById('dentalbv-step1-upload-form');
        if (dentalBvStep1Form) {
            dentalBvStep1Form.addEventListener('submit', function() {
                showProcessingModal('Processing Step 1', 'Uploading and processing Dental BV Step 1 files...');
                const btn = document.getElementById('dentalbv-step1-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const dentalBvStep2Form = document.getElementById('dentalbv-step2-upload-form');
        if (dentalBvStep2Form) {
            dentalBvStep2Form.addEventListener('submit', function() {
                showProcessingModal('Processing Step 2', 'Comparing Today vs Previous Day files...');
                const btn = document.getElementById('dentalbv-step2-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const dentalBvStep3Form = document.getElementById('dentalbv-step3-upload-form');
        if (dentalBvStep3Form) {
            dentalBvStep3Form.addEventListener('submit', function() {
                showProcessingModal('Processing Step 3', 'Comparing Raw Smilelink vs Consolidated...');
                const btn = document.getElementById('dentalbv-step3-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const dentalBvDownloadStep1Form = document.getElementById('dentalbv-download-step1-form');
        if (dentalBvDownloadStep1Form) {
            dentalBvDownloadStep1Form.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(dentalBvDownloadStep1Form, {
                    buttonId: 'dentalbv-download-step1-btn',
                    title: 'Preparing download',
                    message: 'Building your Dental BV Step 1 file. Please wait…',
                    redirectTab: 'dentalbv',
                    defaultFilename: 'dental_bv_step1_output.xlsx',
                });
            });
        }
        const dentalBvDownloadStep2Form = document.getElementById('dentalbv-download-step2-form');
        if (dentalBvDownloadStep2Form) {
            dentalBvDownloadStep2Form.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(dentalBvDownloadStep2Form, {
                    buttonId: 'dentalbv-download-step2-btn',
                    title: 'Preparing download',
                    message: 'Building your Dental BV Step 2 file. Please wait…',
                    redirectTab: 'dentalbv',
                    defaultFilename: 'dental_bv_step2_output.xlsx',
                });
            });
        }
        const dentalBvDownloadStep3Form = document.getElementById('dentalbv-download-step3-form');
        if (dentalBvDownloadStep3Form) {
            dentalBvDownloadStep3Form.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(dentalBvDownloadStep3Form, {
                    buttonId: 'dentalbv-download-step3-btn',
                    title: 'Preparing download',
                    message: 'Building your Dental BV Step 3 file. Please wait…',
                    redirectTab: 'dentalbv',
                    defaultFilename: 'dental_bv_step3_output.xlsx',
                });
            });
        }
        const dentalBvDownloadFinalForm = document.getElementById('dentalbv-download-final-form');
        if (dentalBvDownloadFinalForm) {
            dentalBvDownloadFinalForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(dentalBvDownloadFinalForm, {
                    buttonId: 'dentalbv-download-final-btn',
                    title: 'Preparing download',
                    message: 'Building your combined Dental BV report. Please wait…',
                    redirectTab: 'dentalbv',
                    defaultFilename: 'dental_bv_report.xlsx',
                });
            });
        }

        const nhUploadForm = document.getElementById('nh-upload-form');
        if (nhUploadForm) {
            nhUploadForm.addEventListener('submit', function() {
                showProcessingModal('Uploading', 'Reading NH Allocation file…');
                const btn = document.getElementById('nh-upload-btn');
                if (btn) btn.disabled = true;
            });
        }
        const nhSheetForm = document.getElementById('nh-sheet-form');
        if (nhSheetForm) {
            nhSheetForm.addEventListener('submit', function() {
                showProcessingModal('Loading sheet', 'Reading remark values from the selected sheet…');
                const btn = document.getElementById('nh-sheet-btn');
                if (btn) btn.disabled = true;
            });
        }
        const nhRemarkForm = document.getElementById('nh-remark-form');
        if (nhRemarkForm) {
            nhRemarkForm.addEventListener('submit', function() {
                showProcessingModal('Filtering', 'Excluding selected remarks from the first file…');
                const btn = document.getElementById('nh-remark-exclude-btn');
                if (btn) btn.disabled = true;
            });
        }
        const nhUpload2Form = document.getElementById('nh-upload2-form');
        if (nhUpload2Form) {
            nhUpload2Form.addEventListener('submit', function() {
                showProcessingModal('Uploading', 'Reading Step 2 file(s)…');
                const btn = document.getElementById('nh-upload2-btn');
                if (btn) btn.disabled = true;
            });
        }
        const nhSheetSelectForm = document.getElementById('nh-sheet-select-form');
        if (nhSheetSelectForm) {
            nhSheetSelectForm.addEventListener('submit', function() {
                showProcessingModal('Merging', 'Combining Step 1 and Step 2 data into NH Allocation report…');
                const btn = document.getElementById('nh-merge-btn');
                if (btn) btn.disabled = true;
            });
        }
        const nhDownloadForm = document.getElementById('nh-download-form');
        if (nhDownloadForm) {
            nhDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(nhDownloadForm, {
                    buttonId: 'nh-download-btn',
                    title: 'Preparing download',
                    message: 'Building your NH Allocation workbook. Please wait…',
                    redirectTab: 'nhallocation',
                    defaultFilename: 'nh_allocation_report.xlsx',
                });
            });
        }

        const aptUploadForm = document.getElementById('apt-upload-form');
        if (aptUploadForm) {
            aptUploadForm.addEventListener('submit', function() {
                showProcessingModal('Uploading', 'Reading file...');
                const btn = document.getElementById('apt-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const aptSheetForm = document.getElementById('apt-sheet-form');
        if (aptSheetForm) {
            aptSheetForm.addEventListener('submit', function() {
                showProcessingModal('Loading sheet', 'Reading columns and remark values from your selection…');
                const btn = document.getElementById('apt-sheet-btn');
                if (btn) btn.disabled = true;
            });
        }

        const aptProcessForm = document.getElementById('apt-process-form');
        if (aptProcessForm) {
            aptProcessForm.addEventListener('submit', function() {
                showProcessingModal('Calculating', 'Computing agent productivity...');
                const btn = document.getElementById('apt-process-btn');
                if (btn) btn.disabled = true;
            });
        }

        const aptDownloadForm = document.getElementById('apt-download-form');
        if (aptDownloadForm) {
            aptDownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(aptDownloadForm, {
                    buttonId: 'apt-download-btn',
                    title: 'Preparing download',
                    message: 'Building your agent productivity report. Please wait…',
                    redirectTab: 'agentproductivity',
                    defaultFilename: 'agent_productivity_report.xlsx',
                });
            });
        }

        const mabStep1UploadForm = document.getElementById('mab-step1-upload-form');
        if (mabStep1UploadForm) {
            mabStep1UploadForm.addEventListener('submit', function() {
                showProcessingModal('Uploading files', 'Reading uploaded workbooks and sheet names...');
                const btn = document.getElementById('mab-step1-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep1SheetForm = document.getElementById('mab-step1-sheet-form');
        if (mabStep1SheetForm) {
            mabStep1SheetForm.addEventListener('submit', function(ev) {
                const submitter = ev.submitter;
                if (submitter && submitter.id === 'mab-step1-combined-download-btn') {
                    ev.preventDefault();
                    const tempForm = document.createElement('form');
                    tempForm.action = '/download_master_allocation_builder_step1_combined';
                    tempForm.method = 'post';
                    const selects = mabStep1SheetForm.querySelectorAll('select[name^="sheet_"]');
                    selects.forEach(sel => {
                        const input = document.createElement('input');
                        input.type = 'hidden';
                        input.name = sel.name;
                        input.value = sel.value || '';
                        tempForm.appendChild(input);
                    });
                    void submitDownloadFormAsBlob(tempForm, {
                        buttonId: 'mab-step1-combined-download-btn',
                        title: 'Preparing download',
                        message: 'Combining selected sheets exactly as-is. Please wait...',
                        redirectTab: 'masterallocationbuilder',
                        defaultFilename: 'step1_combined.xlsx',
                    });
                    return;
                }

                showProcessingModal('Loading values', 'Collecting unique Appointment Date and Remark values...');
                const btn = document.getElementById('mab-step1-load-dates-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep1GenerateForm = document.getElementById('mab-step1-generate-form');
        if (mabStep1GenerateForm) {
            mabStep1GenerateForm.addEventListener('submit', function() {
                showProcessingModal('Generating output', 'Applying exclusions and removing duplicate patients...');
                const btn = document.getElementById('mab-step1-generate-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep1DownloadForm = document.getElementById('mab-step1-download-form');
        if (mabStep1DownloadForm) {
            mabStep1DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(mabStep1DownloadForm, {
                    buttonId: 'mab-step1-download-btn',
                    title: 'Preparing download',
                    message: 'Building your Work Done file. Please wait...',
                    redirectTab: 'masterallocationbuilder',
                    defaultFilename: 'work_done.xlsx',
                });
            });
        }

        const mabStep2UploadForm = document.getElementById('mab-step2-upload-form');
        if (mabStep2UploadForm) {
            mabStep2UploadForm.addEventListener('submit', function() {
                showProcessingModal('Uploading files', 'Reading Step 2 workbooks and sheet names...');
                const btn = document.getElementById('mab-step2-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep2SheetForm = document.getElementById('mab-step2-sheet-form');
        if (mabStep2SheetForm) {
            mabStep2SheetForm.addEventListener('submit', function() {
                showProcessingModal('Loading values', 'Collecting unique Agent Name or Status values...');
                const btn = document.getElementById('mab-step2-load-values-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep2GenerateForm = document.getElementById('mab-step2-generate-form');
        if (mabStep2GenerateForm) {
            mabStep2GenerateForm.addEventListener('submit', function() {
                showProcessingModal('Generating output', 'Applying selected values and resolving duplicate patients...');
                const btn = document.getElementById('mab-step2-generate-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep2DownloadForm = document.getElementById('mab-step2-download-form');
        if (mabStep2DownloadForm) {
            mabStep2DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(mabStep2DownloadForm, {
                    buttonId: 'mab-step2-download-btn',
                    title: 'Preparing download',
                    message: 'Building your Previous Allocation Master file. Please wait...',
                    redirectTab: 'masterallocationbuilder',
                    defaultFilename: 'previous_allocation_master.xlsx',
                });
            });
        }

        const mabStep3UploadForm = document.getElementById('mab-step3-upload-form');
        if (mabStep3UploadForm) {
            mabStep3UploadForm.addEventListener('submit', function() {
                showProcessingModal('Uploading file', 'Reading Comparison Tool output workbook...');
                const btn = document.getElementById('mab-step3-upload-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep3GenerateForm = document.getElementById('mab-step3-generate-form');
        if (mabStep3GenerateForm) {
            mabStep3GenerateForm.addEventListener('submit', function() {
                showProcessingModal('Generating output', 'Removing overlaps and merging with Step 1 data...');
                const btn = document.getElementById('mab-step3-generate-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep3DownloadForm = document.getElementById('mab-step3-download-form');
        if (mabStep3DownloadForm) {
            mabStep3DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(mabStep3DownloadForm, {
                    buttonId: 'mab-step3-download-btn',
                    title: 'Preparing download',
                    message: 'Building your Step 3 merged file. Please wait...',
                    redirectTab: 'masterallocationbuilder',
                    defaultFilename: 'master_allocation_builder_step3_merged.xlsx',
                });
            });
        }

        const mabStep4GenerateForm = document.getElementById('mab-step4-generate-form');
        if (mabStep4GenerateForm) {
            mabStep4GenerateForm.addEventListener('submit', function() {
                showProcessingModal('Generating output', 'Comparing Step 3 with Step 2 and building final master file...');
                const btn = document.getElementById('mab-step4-generate-btn');
                if (btn) btn.disabled = true;
            });
        }

        const mabStep4DownloadForm = document.getElementById('mab-step4-download-form');
        if (mabStep4DownloadForm) {
            mabStep4DownloadForm.addEventListener('submit', function(ev) {
                ev.preventDefault();
                void submitDownloadFormAsBlob(mabStep4DownloadForm, {
                    buttonId: 'mab-step4-download-btn',
                    title: 'Preparing download',
                    message: 'Building your Final Master Allocation file. Please wait...',
                    redirectTab: 'masterallocationbuilder',
                    defaultFilename: 'final_master_allocation.xlsx',
                });
            });
        }

        // Reset forms - show modal when form is submitted (HTML confirm already handled)
        const resetForms = document.querySelectorAll('form[action*="reset"]');
        resetForms.forEach(form => {
            form.addEventListener('submit', function() {
                // Show modal - HTML onsubmit confirm already handled the confirmation
                showProcessingModal('Resetting', 'Clearing all data and files');
            });
        });

        // Save scroll position before any form-driven action/navigation.
        document.querySelectorAll('form').forEach(form => {
            form.addEventListener('submit', function() {
                saveScrollState();
            });
        });
        window.addEventListener('beforeunload', function() {
            saveScrollState();
        });

        function toggleAllAptRemarks(source) {
            var checkboxes = document.querySelectorAll('.apt-remark-cb');
            checkboxes.forEach(function(cb) { cb.checked = source.checked; });
        }

        function toggleAllNhRemarks(source) {
            var checkboxes = document.querySelectorAll('.nh-remark-cb');
            checkboxes.forEach(function(cb) { cb.checked = source.checked; });
        }

        // Auto-scroll results to bottom
        function scrollResults() {
            const results = document.getElementById('results');
            results.scrollTop = results.scrollHeight;
        }

        // Scroll results on page load
        window.onload = function() {
            scrollResults();
            
            // Hide processing modal on page load (in case it was left open)
            hideProcessingModal();
            
            // Check URL parameter for active tab
            const urlParams = new URLSearchParams(window.location.search);
            const activeTab = urlParams.get('tab');
            if (activeTab === 'conversion') {
                switchTab('conversion', true);
            } else if (activeTab === 'insurance') {
                switchTab('insurance', true);
            } else if (activeTab === 'remarks') {
                switchTab('remarks', true);
            } else if (activeTab === 'appointment') {
                switchTab('appointment', true);
            } else if (activeTab === 'smartassist') {
                switchTab('smartassist', true);
            } else if (activeTab === 'consolidate') {
                switchTab('consolidate', true);
            } else if (activeTab === 'reallocation') {
                switchTab('reallocation', true);
            } else if (activeTab === 'comparison') {
                switchTab('comparison', true);
            } else if (activeTab === 'general') {
                switchTab('general', true);
            } else if (activeTab === 'removeduplicate') {
                switchTab('removeduplicate', true);
            } else if (activeTab === 'datacleanser') {
                switchTab('datacleanser', true);
            } else if (activeTab === 'agentremarktransfer') {
                switchTab('agentremarktransfer', true);
            } else if (activeTab === 'evallocation') {
                switchTab('evallocation', true);
            } else if (activeTab === 'dentalbv') {
                switchTab('dentalbv', true);
            } else if (activeTab === 'agentproductivity') {
                switchTab('agentproductivity', true);
            } else if (activeTab === 'nhallocation') {
                switchTab('nhallocation', true);
            } else if (activeTab === 'masterallocationbuilder') {
                switchTab('masterallocationbuilder', true);
            } else if (activeTab === 'airpay') {
                switchTab('airpay', true);
            }

            // Restore scroll where user was before the last action.
            restoreScrollState();
            // Also keep per-menu/tab scroll behavior consistent.
            saveCurrentTabScroll();
            
            // Show toast notification for conversion validation and processing
            {% if conversion_result %}
            var result = `{{ conversion_result | safe }}`;
            if (result.includes('processing completed successfully')) {
                showToast('✅ Processing completed! Formatted Insurance column added to all sheets.', false);
            } else if (result.includes('Validation successful')) {
                showToast('✅ Validation successful! Insurance Note column found in all sheets.', false);
            } else if (result.includes('Validation Error') || result.includes('❌ Error')) {
                var errorMsg = result.split('\\n')[0];
                showToast(errorMsg, true);
            }
            {% endif %}
        }
        
        // Helper function to switch tab programmatically
        function switchTabProgrammatically(tabName) {
            // Hide all tab contents
            document.querySelectorAll('.tab-content').forEach(content => {
                content.classList.remove('active');
            });
            
            // Remove active class from all tabs
            document.querySelectorAll('.tab').forEach(tab => {
                tab.classList.remove('active');
            });
            
            // Show selected tab content
            document.getElementById(tabName + '-tab').classList.add('active');
            
            // Add active class to corresponding tab button
            const tabs = document.querySelectorAll('.tab');
            tabs.forEach(tab => {
                if (tab.textContent.includes(tabName === 'comparison' ? 'Comparison' : 'Conversion')) {
                    tab.classList.add('active');
                }
            });
        }
    </script>
</body>
</html>
"""

# State abbreviations mapping
STATE_ABBREVIATIONS = {
    "AL": "Alabama",
    "AK": "Alaska",
    "AR": "Arkansas",
    "AZ": "Arizona",
    "CA": "California",
    "CO": "Colorado",
    "CT": "Connecticut",
    "DE": "Delaware",
    "DC": "District of Columbia",
    "FL": "Florida",
    "GA": "Georgia",
    "HI": "Hawaii",
    "ID": "Idaho",
    "IL": "Illinois",
    "IN": "Indiana",
    "IA": "Iowa",
    "KS": "Kansas",
    "KY": "Kentucky",
    "LA": "Louisiana",
    "ME": "Maine",
    "MD": "Maryland",
    "MA": "Massachusetts",
    "MI": "Michigan",
    "MN": "Minnesota",
    "MS": "Mississippi",
    "MO": "Missouri",
    "MT": "Montana",
    "NE": "Nebraska",
    "NV": "Nevada",
    "NH": "New Hampshire",
    "NJ": "New Jersey",
    "NM": "New Mexico",
    "NY": "New York",
    "NC": "North Carolina",
    "ND": "North Dakota",
    "OH": "Ohio",
    "OK": "Oklahoma",
    "OR": "Oregon",
    "PA": "Pennsylvania",
    "RI": "Rhode Island",
    "SC": "South Carolina",
    "SD": "South Dakota",
    "TN": "Tennessee",
    "TX": "Texas",
    "UT": "Utah",
    "VT": "Vermont",
    "VA": "Virginia",
    "WA": "Washington",
    "WV": "West Virginia",
    "WI": "Wisconsin",
    "WY": "Wyoming",
}


def expand_state_abbreviations(text):
    """Expand state abbreviations to full state names - only if the entire text is an abbreviation"""
    if pd.isna(text):
        return text

    text_str = str(text).strip()

    # Check if the entire text (case-insensitive) is a state abbreviation
    # Only expand if it's exactly an abbreviation, not if abbreviation appears within a longer word
    text_upper = text_str.upper()
    if text_upper in STATE_ABBREVIATIONS:
        return STATE_ABBREVIATIONS[text_upper]

    # If not a direct match, return the original text unchanged
    # This preserves full state names like "Arizona", "Minnesota", etc.
    return text_str


def format_insurance_name(insurance_text):
    """Format insurance name to match expected format"""
    if pd.isna(insurance_text):
        return insurance_text

    insurance_str = str(insurance_text).strip()

    # Handle special cases first
    if insurance_str.upper() == "NO INSURANCE":
        return "No Insurance"
    elif insurance_str.upper() == "PATIENT NOT FOUND":
        return "PATIENT NOT FOUND"
    elif insurance_str.upper() == "DUPLICATE":
        return "DUPLICATE"
    elif re.search(r"no\s+patient\s+chart", insurance_str, re.IGNORECASE):
        return "No Patient chart"

    # Extract company name before "Ph#"
    if "Ph#" in insurance_str:
        company_name = insurance_str.split("Ph#")[0].strip()
    else:
        company_name = insurance_str

    # Remove "Primary" and "Secondary" text
    company_name = re.sub(r"\s*\(Primary\)", "", company_name, flags=re.IGNORECASE)
    company_name = re.sub(r"\s*\(Secondary\)", "", company_name, flags=re.IGNORECASE)
    company_name = re.sub(r"\s*Primary", "", company_name, flags=re.IGNORECASE)
    company_name = re.sub(r"\s*Secondary", "", company_name, flags=re.IGNORECASE)

    # If already formatted as "DD [State]", preserve it (don't reformat)
    if re.match(r"^dd\s+", company_name, re.IGNORECASE):
        # Extract the state part
        state_part = re.sub(r"^dd\s+", "", company_name, flags=re.IGNORECASE).strip()
        # Remove any trailing text (like "Ph#")
        state_part = re.split(r"\s*[,\|;]\s*|\s+Ph#", state_part, flags=re.IGNORECASE)[
            0
        ].strip()
        # Capitalize properly (Title Case) if not already uppercase
        if state_part and not state_part.isupper():
            state_part = state_part.title()
        return f"DD {state_part}"

    # Handle Delta Dental variations
    if re.search(r"delta\s+dental", company_name, re.IGNORECASE):
        # Extract state from Delta Dental - handles "Delta Dental Arizona", "Delta Dental of Arizona", etc.
        delta_match = re.search(
            r"delta\s+dental\s+(?:of\s+)?(.+)", company_name, re.IGNORECASE
        )
        if delta_match:
            state = delta_match.group(1).strip()
            # Remove any trailing text after state (like "Ph#" or other info)
            # Split on common separators and take first part
            state = re.split(r"\s*[,\|;]\s*|\s+Ph#", state, flags=re.IGNORECASE)[
                0
            ].strip()
            # Expand state abbreviations (e.g., "AZ" -> "Arizona")
            state = expand_state_abbreviations(state)
            # Capitalize properly (Title Case)
            if state and not state.isupper():
                state = state.title()
            return f"DD {state}"
        else:
            return "DD"

    # Handle Anthem variations FIRST (before BCBS to avoid conflicts)
    if re.search(
        r"anthem|blue\s+cross.*anthem|anthem.*blue\s+cross", company_name, re.IGNORECASE
    ):
        return "Anthem"

    # Handle BCBS variations
    elif re.search(
        r"bcbs|bc/bs|bc\s+of|blue\s+cross|blue\s+shield|bcbbs",
        company_name,
        re.IGNORECASE,
    ):
        # Check for full "Blue Cross Blue Shield" pattern first
        if re.search(r"blue\s+cross\s+blue\s+shield", company_name, re.IGNORECASE):
            # Extract state from "Blue Cross Blue Shield of [State]"
            bcbs_match = re.search(
                r"blue\s+cross\s+blue\s+shield\s+(?:of\s+)?(.+)",
                company_name,
                re.IGNORECASE,
            )
            if bcbs_match:
                state = bcbs_match.group(1).strip()
                # Expand state abbreviations
                state = expand_state_abbreviations(state)
                return f"BCBS {state}"
            else:
                return "BCBS"
        # Handle BC/BS patterns
        elif re.search(r"bc/bs", company_name, re.IGNORECASE):
            bcbs_match = re.search(
                r"bc/bs\s+(?:of\s+)?(.+)", company_name, re.IGNORECASE
            )
            if bcbs_match:
                state = bcbs_match.group(1).strip()
                # Expand state abbreviations
                state = expand_state_abbreviations(state)
                return f"BCBS {state}"
            else:
                return "BCBS"
        # Handle BC Of patterns
        elif re.search(r"bc\s+of", company_name, re.IGNORECASE):
            bcbs_match = re.search(r"bc\s+of\s+(.+)", company_name, re.IGNORECASE)
            if bcbs_match:
                state = bcbs_match.group(1).strip()
                # Expand state abbreviations
                state = expand_state_abbreviations(state)
                return f"BCBS {state}"
            else:
                return "BCBS"
        # Handle BCBBS typo
        elif re.search(r"bcbbs", company_name, re.IGNORECASE):
            return "BCBS"
        # Handle other BCBS patterns
        else:
            bcbs_match = re.search(
                r"(?:bcbs|blue\s+cross|blue\s+shield)\s+(?:of\s+)?(.+)",
                company_name,
                re.IGNORECASE,
            )
            if bcbs_match:
                state = bcbs_match.group(1).strip()
                # Expand state abbreviations
                state = expand_state_abbreviations(state)
                return f"BCBS {state}"
            else:
                return "BCBS"

    # Handle other specific companies
    elif re.search(r"metlife|met\s+life", company_name, re.IGNORECASE):
        return "Metlife"
    elif re.search(r"cigna", company_name, re.IGNORECASE):
        return "Cigna"
    elif re.search(r"aarp", company_name, re.IGNORECASE):
        return "AARP"
    elif re.search(r"adn\s+administrators", company_name, re.IGNORECASE):
        return "ADN Administrators"
    elif re.search(r"beam", company_name, re.IGNORECASE):
        return "Beam"
    elif re.search(
        r"uhc|united.*health|united.*heal|unitedhelathcare", company_name, re.IGNORECASE
    ):
        return "UHC"
    elif re.search(r"teamcare", company_name, re.IGNORECASE):
        return "Teamcare"
    elif re.search(r"humana", company_name, re.IGNORECASE):
        return "Humana"
    elif re.search(r"aetna", company_name, re.IGNORECASE):
        return "Aetna"
    elif re.search(r"guardian", company_name, re.IGNORECASE):
        return "Guardian"
    elif re.search(r"g\s*e\s*h\s*a", company_name, re.IGNORECASE):
        return "GEHA"
    elif re.search(r"principal", company_name, re.IGNORECASE):
        return "Principal"
    elif re.search(r"ameritas", company_name, re.IGNORECASE):
        return "Ameritas"
    elif re.search(r"physicians\s+mutual", company_name, re.IGNORECASE):
        return "Physicians Mutual"
    elif re.search(r"mutual\s+of\s+omaha", company_name, re.IGNORECASE):
        return "Mutual Omaha"
    elif re.search(r"sunlife|sun\s+life", company_name, re.IGNORECASE):
        return "Sunlife"
    elif re.search(r"liberty(?:\s+dental)?", company_name, re.IGNORECASE):
        return "Liberty Dental Plan"
    elif re.search(r"careington", company_name, re.IGNORECASE):
        return "Careington Benefit Solutions"
    elif re.search(r"automated\s+benefit", company_name, re.IGNORECASE):
        return "Automated Benefit Services Inc"
    elif re.search(r"network\s+health", company_name, re.IGNORECASE):
        # Check if it has "Wisconsin" in the name
        if re.search(r"wisconsin", company_name, re.IGNORECASE):
            return "Network Health Wisconsin"
        else:
            return "Network Health Go"
    elif re.search(r"regence", company_name, re.IGNORECASE):
        return "REGENCE BCBS"
    elif re.search(r"united\s+concordia", company_name, re.IGNORECASE):
        return "United Concordia"
    elif re.search(r"medical\s+mutual", company_name, re.IGNORECASE):
        return "Medical Mutual"
    elif re.search(r"blue\s+care\s+dental", company_name, re.IGNORECASE):
        return "Blue Care Dental"
    elif re.search(r"dominion\s+dental", company_name, re.IGNORECASE):
        return "Dominion Dental"
    elif re.search(r"carefirst", company_name, re.IGNORECASE):
        return "CareFirst BCBS"
    elif re.search(r"health\s*partners", company_name, re.IGNORECASE):
        # Check if it has "of [State]" pattern
        if re.search(r"health\s*partners\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(
                r"health\s*partners\s+of\s+(.+)", company_name, re.IGNORECASE
            )
            state = state_match.group(1).strip()
            return f"Health Partners {state}"
        else:
            return "Health Partners"
    elif re.search(r"keenan", company_name, re.IGNORECASE):
        return "Keenan"
    elif re.search(r"wilson\s+mcshane", company_name, re.IGNORECASE):
        return "Wilson McShane- Delta Dental"
    elif re.search(r"standard\s+(?:life\s+)?insurance", company_name, re.IGNORECASE):
        return "Standard Life Insurance"
    elif re.search(r"plan\s+for\s+health", company_name, re.IGNORECASE):
        return "Plan for Health"
    elif re.search(r"kansas\s+city", company_name, re.IGNORECASE):
        return "Kansas City"
    elif re.search(r"the\s+guardian", company_name, re.IGNORECASE):
        return "The Guardian"
    elif re.search(r"community\s+dental", company_name, re.IGNORECASE):
        return "Community Dental Associates"
    elif re.search(r"northeast\s+delta\s+dental", company_name, re.IGNORECASE):
        return "Northeast Delta Dental"
    elif re.search(r"say\s+cheese\s+dental", company_name, re.IGNORECASE):
        return "Say Cheese Dental Network"
    elif re.search(r"dentaquest", company_name, re.IGNORECASE):
        return "Dentaquest"
    elif re.search(r"umr", company_name, re.IGNORECASE):
        return "UMR"
    elif re.search(r"mhbp", company_name, re.IGNORECASE):
        return "MHBP"
    elif re.search(r"united\s+states\s+army", company_name, re.IGNORECASE):
        return "United States Army"
    elif re.search(r"conversion\s+default", company_name, re.IGNORECASE):
        return "CONVERSION DEFAULT - Do NOT Delete! Change Pt Ins!"
    elif re.search(r"equitable", company_name, re.IGNORECASE):
        return "Equitable"
    elif re.search(r"manhattan\s+life", company_name, re.IGNORECASE):
        return "Manhattan Life"
    elif re.search(r"ucci", company_name, re.IGNORECASE):
        return "UCCI"
    elif re.search(r"ccpoa|cc\s*poa|c\s+c\s+p\s+o\s+a", company_name, re.IGNORECASE):
        return "CCPOA"
    elif re.search(
        r"dd\s+of|dd\s+[a-z]{2}|delta\s+dental|dental\s+dental|denta\s+dental|dleta\s+dental|dektal?\s+dental",
        company_name,
        re.IGNORECASE,
    ):
        # Extract state from various Delta Dental patterns
        # Handle DD OF [State] pattern
        if re.search(r"dd\s+of\s+([a-z]{2})", company_name, re.IGNORECASE):
            state_match = re.search(
                r"dd\s+of\s+([a-z]{2})", company_name, re.IGNORECASE
            )
            state = state_match.group(1).upper()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle DD [State] pattern - only match if it's exactly 2 letters (abbreviation) followed by word boundary
        elif re.search(r"dd\s+([a-z]{2})\b", company_name, re.IGNORECASE):
            state_match = re.search(r"dd\s+([a-z]{2})\b", company_name, re.IGNORECASE)
            state = state_match.group(1).upper()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle DD [Full State Name] pattern - for cases like "DD Pennsylvania"
        elif re.search(r"^dd\s+([a-z]{3,})", company_name, re.IGNORECASE):
            state_match = re.search(r"^dd\s+([a-z]{3,})", company_name, re.IGNORECASE)
            state = state_match.group(1).strip()
            # Remove any trailing text after state (like "Ph#" or other info)
            state = re.split(r"\s*[,\|;]\s*|\s+Ph#", state, flags=re.IGNORECASE)[
                0
            ].strip()
            # Don't expand abbreviations - preserve full state name
            # Capitalize properly (Title Case)
            if state and not state.isupper():
                state = state.title()
            return f"DD {state}"
        # Handle Delta Dental of [State] pattern
        elif re.search(r"delta\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(
                r"delta\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE
            )
            state = state_match.group(1).strip()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle Dental Dental Of [State] pattern
        elif re.search(r"dental\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(
                r"dental\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE
            )
            state = state_match.group(1).strip()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle Denta Dental Of [State] pattern
        elif re.search(r"denta\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(
                r"denta\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE
            )
            state = state_match.group(1).strip()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle Dleta Dental of [State] pattern
        elif re.search(r"dleta\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(
                r"dleta\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE
            )
            state = state_match.group(1).strip()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle Dekta Dental of [State] pattern
        elif re.search(r"dektal?\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(
                r"dektal?\s+dental\s+of\s+(.+)", company_name, re.IGNORECASE
            )
            state = state_match.group(1).strip()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle Dental of [State] pattern
        elif re.search(r"dental\s+of\s+(.+)", company_name, re.IGNORECASE):
            state_match = re.search(r"dental\s+of\s+(.+)", company_name, re.IGNORECASE)
            state = state_match.group(1).strip()
            state = expand_state_abbreviations(state)
            return f"DD {state}"
        # Handle Dental Network of America
        elif re.search(r"dental\s+network\s+of\s+america", company_name, re.IGNORECASE):
            return "DD Network of America"
        # Default DD
        else:
            return "DD"

    # If no specific pattern matches, return the cleaned company name
    return company_name.strip()


def normalize_patient_id(patient_id_val):
    """Normalize patient ID for consistent matching - handles numeric, string, whitespace, leading zeros"""
    if pd.isna(patient_id_val):
        return None

    # Convert to string first
    patient_id_str = str(patient_id_val).strip()

    if not patient_id_str:
        return None

    # Try to convert to number to remove leading zeros and scientific notation
    try:
        # If it's a number, convert to int (removes leading zeros and decimals)
        if "." in patient_id_str:
            num_val = float(patient_id_str)
            # If it's a whole number, convert to int
            if num_val.is_integer():
                return str(int(num_val))
            else:
                return str(num_val)
        else:
            num_val = int(patient_id_str)
            return str(num_val)
    except (ValueError, OverflowError):
        # If it's not a number, return the cleaned string
        return patient_id_str.strip()


def compare_patient_names(raw_df, previous_df):
    """Compare Patient ID from Appointment report with PATID from Smart Assist and add insurance columns"""
    global merge_file2_data  # Access Conversion Report data for replacing CONVERSION values
    try:
        # Debug: Show available columns
        raw_columns = list(raw_df.columns)
        previous_columns = list(previous_df.columns)

        # Function to find specific column names
        def find_column(columns, target_names):
            """Find column matching any of the target names (case-insensitive)"""
            for col in columns:
                col_lower = col.lower().strip()
                for target in target_names:
                    if col_lower == target.lower().strip():
                        return col
            return None

        # Find Patient ID in raw file (Appointment report)
        raw_patient_col = find_column(
            raw_columns, ["Patient ID", "PatientID", "patient id"]
        )
        if not raw_patient_col:
            # Try flexible search as fallback
            for col in raw_columns:
                if "patient" in col.lower() and "id" in col.lower():
                    raw_patient_col = col
                    break

        # Find PATID in previous file (Smart Assist) - now also checking for "Patient ID"
        previous_patient_col = find_column(
            previous_columns,
            [
                "PATID",
                "PatID",
                "patid",
                "PAT ID",
                "Patient ID",
                "PatientID",
                "patient id",
            ],
        )
        if not previous_patient_col:
            # Try flexible search as fallback
            for col in previous_columns:
                col_lower = col.lower().strip()
                if (
                    "patid" in col_lower
                    or "pat id" in col_lower
                    or ("patient" in col_lower and "id" in col_lower)
                ):
                    previous_patient_col = col
                    break

        if not previous_patient_col:
            return (
                f"❌ Error: 'PATID' or 'Patient ID' column not found in Smart Assist file.\nAvailable columns: {previous_columns}",
                None,
            )

        # Find insurance columns in Smart Assist file, or create them if missing
        primary_ins_col = find_column(
            previous_columns,
            [
                "Dental Primary Ins Carr",
                "DentalPrimaryInsCarr",
                "Dental Primary Insurance Carrier",
            ],
        )
        secondary_ins_col = find_column(
            previous_columns,
            [
                "Dental Secondary Ins Carr",
                "DentalSecondaryInsCarr",
                "Dental Secondary Insurance Carrier",
            ],
        )

        # Create a working copy of the Smart Assist DataFrame
        smart_assist_df = previous_df.copy()

        # Track if columns were added
        columns_added = []

        # Add missing insurance columns if they don't exist
        if not primary_ins_col:
            primary_ins_col = "Dental Primary Ins Carr"
            smart_assist_df[primary_ins_col] = ""
            columns_added.append(primary_ins_col)

        if not secondary_ins_col:
            secondary_ins_col = "Dental Secondary Ins Carr"
            smart_assist_df[secondary_ins_col] = ""
            columns_added.append(secondary_ins_col)

        # Check if Patient ID column exists in raw file
        if not raw_patient_col:
            return (
                f"❌ Error: 'Patient ID' column not found in Appointment report file.\nAvailable columns: {raw_columns}",
                None,
            )

        # Find insurance columns in Appointment Report file (more flexible search)
        appointment_primary_col = None
        appointment_secondary_col = None

        # Try exact matches first
        appointment_primary_col = find_column(
            raw_columns,
            [
                "Dental Primary Ins Carr",
                "DentalPrimaryInsCarr",
                "Dental Primary Insurance Carrier",
            ],
        )
        appointment_secondary_col = find_column(
            raw_columns,
            [
                "Dental Secondary Ins Carr",
                "DentalSecondaryInsCarr",
                "Dental Secondary Insurance Carrier",
            ],
        )

        # If not found, try partial matches
        if not appointment_primary_col:
            for col in raw_columns:
                col_lower = col.lower()
                if ("primary" in col_lower and "ins" in col_lower) or (
                    "primary" in col_lower and "insurance" in col_lower
                ):
                    appointment_primary_col = col
                    break

        if not appointment_secondary_col:
            for col in raw_columns:
                col_lower = col.lower()
                if ("secondary" in col_lower and "ins" in col_lower) or (
                    "secondary" in col_lower and "insurance" in col_lower
                ):
                    appointment_secondary_col = col
                    break

        # Create a mapping from Patient ID to insurance data in Appointment Report
        appointment_insurance_map = {}
        for idx, row in raw_df.iterrows():
            patient_id_val = row[raw_patient_col]
            # Normalize patient ID for consistent matching
            patient_id = normalize_patient_id(patient_id_val)
            if patient_id:
                primary_value = ""
                secondary_value = ""

                if appointment_primary_col:
                    primary_val = row[appointment_primary_col]
                    if pd.notna(primary_val):
                        primary_value = str(primary_val).strip()

                if appointment_secondary_col:
                    secondary_val = row[appointment_secondary_col]
                    if pd.notna(secondary_val):
                        secondary_value = str(secondary_val).strip()

                appointment_insurance_map[patient_id] = {
                    "primary": primary_value,
                    "secondary": secondary_value,
                }

        # Build mapping from Patient ID to conversion insurance + row payload.
        # Insurance fallback order is Appointment -> Conversion -> "No Insurance".
        conversion_insurance_map = {}  # Primary insurance mapping
        conversion_secondary_insurance_map = {}  # Secondary insurance mapping
        conversion_appt_date_map = {}  # Appointment date mapping from Conversion ("Appt Date" etc.)
        conversion_row_map = {}  # First conversion row per patient ID
        if merge_file2_data:
            # Search through all sheets in Conversion Report.
            for sheet_name, conversion_df in merge_file2_data.items():
                # Find Patient ID column in Conversion Report
                conversion_pat_id_col = None
                for col in conversion_df.columns:
                    col_lower = str(col).lower().strip()
                    # Try exact matches first
                    if col_lower in ["pat id", "patid", "patient id", "patientid"]:
                        conversion_pat_id_col = col
                        break
                # If not found, try flexible matching (pat and id together)
                if not conversion_pat_id_col:
                    for col in conversion_df.columns:
                        col_lower = str(col).lower().strip()
                        if "pat" in col_lower and "id" in col_lower:
                            conversion_pat_id_col = col
                            break

                # Find primary/secondary insurance candidates in Conversion Report.
                # Prefer explicit primary/secondary columns; use generic insurance as fallback.
                conversion_primary_candidates = []
                conversion_secondary_candidates = []
                generic_primary_fallback_candidates = []
                conversion_appt_date_candidates = []
                for col in conversion_df.columns:
                    col_lower = str(col).lower().strip()
                    col_norm = col_lower.replace("_", " ")
                    if "secondary" in col_lower and (
                        "ins" in col_lower or "insurance" in col_lower
                    ):
                        conversion_secondary_candidates.append(col)
                        continue
                    if "primary" in col_lower and (
                        "ins" in col_lower or "insurance" in col_lower
                    ):
                        conversion_primary_candidates.append(col)
                        continue
                    if col_lower in [
                        "insurance",
                        "insurance name",
                        "carrier",
                        "carrier name",
                    ]:
                        generic_primary_fallback_candidates.append(col)
                    if (
                        ("appt" in col_norm and "date" in col_norm)
                        or ("appointment" in col_norm and "date" in col_norm)
                    ):
                        conversion_appt_date_candidates.append(col)

                if not conversion_primary_candidates:
                    conversion_primary_candidates = generic_primary_fallback_candidates

                # Build mapping if Patient ID and at least one insurance column found
                if conversion_pat_id_col:
                    for idx, row in conversion_df.iterrows():
                        pat_id_val = row[conversion_pat_id_col]
                        pat_id = normalize_patient_id(pat_id_val)
                        if pat_id:
                            # Keep the first conversion row for this patient for append flow.
                            if pat_id not in conversion_row_map:
                                conversion_row_map[pat_id] = row

                            # Map primary insurance (prefer first non-empty, but allow later rows
                            # to fill if earlier value was missing).
                            if conversion_primary_candidates:
                                selected_primary = ""
                                for primary_col in conversion_primary_candidates:
                                    ins_val = row[primary_col]
                                    if pd.notna(ins_val):
                                        ins_str = str(ins_val).strip()
                                        if ins_str:
                                            selected_primary = ins_str
                                            break
                                if selected_primary:
                                    existing_primary = conversion_insurance_map.get(
                                        pat_id, ""
                                    )
                                    if not str(existing_primary).strip():
                                        conversion_insurance_map[pat_id] = selected_primary

                            # Map secondary insurance (same fill behavior as primary).
                            if conversion_secondary_candidates:
                                selected_secondary = ""
                                for secondary_col in conversion_secondary_candidates:
                                    ins_val = row[secondary_col]
                                    if pd.notna(ins_val):
                                        ins_str = str(ins_val).strip()
                                        if ins_str:
                                            selected_secondary = ins_str
                                            break
                                if selected_secondary:
                                    existing_secondary = (
                                        conversion_secondary_insurance_map.get(pat_id, "")
                                    )
                                    if not str(existing_secondary).strip():
                                        conversion_secondary_insurance_map[pat_id] = (
                                            selected_secondary
                                        )

                            if conversion_appt_date_candidates:
                                selected_appt_date = ""
                                for appt_col in conversion_appt_date_candidates:
                                    appt_val = row[appt_col]
                                    if pd.notna(appt_val):
                                        appt_str = str(appt_val).strip()
                                        if appt_str and appt_str.lower() not in {"nan", "nat"}:
                                            selected_appt_date = appt_val
                                            break
                                if selected_appt_date != "":
                                    existing_appt = conversion_appt_date_map.get(pat_id, "")
                                    existing_appt_str = str(existing_appt).strip() if existing_appt is not None else ""
                                    if existing_appt_str in {"", "nan", "NaT", "nat"}:
                                        conversion_appt_date_map[pat_id] = selected_appt_date

        def _is_missing_insurance(value):
            """Treat NaN/blank as missing; keep explicit values like 'No Insurance'."""
            if pd.isna(value):
                return True
            return str(value).strip() == ""

        # Use Smart Assist file as the result file (base)
        result_df = smart_assist_df.copy()

        # Find the position of the PATID column in Smart Assist
        patid_col_index = result_df.columns.get_loc(previous_patient_col)

        # Check if insurance columns already exist, if not create them
        primary_col_name = "Dental Primary Ins Carr"
        secondary_col_name = "Dental Secondary Ins Carr"
        appointment_date_col_name = None

        for col in result_df.columns:
            col_norm = str(col).strip().lower().replace("_", " ")
            if col_norm == "appointment date":
                appointment_date_col_name = col
                break
        if appointment_date_col_name is None:
            for col in result_df.columns:
                col_norm = str(col).strip().lower().replace("_", " ")
                if ("appt" in col_norm and "date" in col_norm) or (
                    "appointment" in col_norm and "date" in col_norm
                ):
                    appointment_date_col_name = col
                    break

        if primary_col_name not in result_df.columns:
            result_df.insert(patid_col_index + 1, primary_col_name, "")
        else:
            # Column already exists, initialize empty values if needed
            result_df[primary_col_name] = result_df[primary_col_name].fillna("")

        if secondary_col_name not in result_df.columns:
            # Insert after primary column (or after PATID if primary doesn't exist)
            if primary_col_name in result_df.columns:
                # Find the position of primary column and insert after it
                primary_col_index = result_df.columns.get_loc(primary_col_name)
                result_df.insert(primary_col_index + 1, secondary_col_name, "")
            else:
                # Primary column doesn't exist, insert after PATID
                result_df.insert(patid_col_index + 1, secondary_col_name, "")
        else:
            # Column already exists, initialize empty values if needed
            result_df[secondary_col_name] = result_df[secondary_col_name].fillna("")

        # Ensure OON 20% exists between Dental Secondary Ins Carr and Received date.
        oon_col = None
        for col in result_df.columns:
            if str(col).strip().lower().replace("_", " ") == "oon 20%":
                oon_col = col
                break

        secondary_idx = result_df.columns.get_loc(secondary_col_name)
        target_idx = secondary_idx + 1
        if oon_col is None:
            result_df.insert(target_idx, "OON 20%", "")
        else:
            current_idx = result_df.columns.get_loc(oon_col)
            if current_idx != target_idx:
                oon_data = result_df[oon_col].copy()
                if oon_col != "OON 20%":
                    result_df = result_df.drop(columns=[oon_col])
                else:
                    result_df = result_df.drop(columns=["OON 20%"])
                secondary_idx = result_df.columns.get_loc(secondary_col_name)
                target_idx = secondary_idx + 1
                result_df.insert(target_idx, "OON 20%", oon_data)

        # Ensure Shift exists between Agent Name and Supervisor.
        agent_name_col = None
        supervisor_col = None
        for col in result_df.columns:
            col_norm = str(col).strip().lower().replace("_", " ")
            if col_norm == "agent name":
                agent_name_col = col
            elif col_norm == "supervisor":
                supervisor_col = col
        if agent_name_col and supervisor_col:
            shift_col = None
            for col in result_df.columns:
                if str(col).strip().lower().replace("_", " ") == "shift":
                    shift_col = col
                    break
            agent_idx = result_df.columns.get_loc(agent_name_col)
            supervisor_idx = result_df.columns.get_loc(supervisor_col)
            target_idx = agent_idx + 1
            if shift_col is None:
                result_df.insert(target_idx, "Shift", "")
            else:
                current_idx = result_df.columns.get_loc(shift_col)
                if current_idx != target_idx:
                    shift_data = result_df[shift_col].copy()
                    if shift_col != "Shift":
                        result_df = result_df.drop(columns=[shift_col])
                    else:
                        result_df = result_df.drop(columns=["Shift"])
                    # refresh indexes after drop
                    agent_idx = result_df.columns.get_loc(agent_name_col)
                    supervisor_idx = result_df.columns.get_loc(supervisor_col)
                    target_idx = agent_idx + 1
                    result_df.insert(target_idx, "Shift", shift_data)

        # Ensure Team Leader column exists right after Supervisor.
        supervisor_col = None
        for col in result_df.columns:
            if str(col).strip().lower() == "supervisor":
                supervisor_col = col
                break
        if supervisor_col:
            team_leader_col = None
            for col in result_df.columns:
                if str(col).strip().lower() == "team leader":
                    team_leader_col = col
                    break

            supervisor_idx = result_df.columns.get_loc(supervisor_col)
            if team_leader_col is None:
                result_df.insert(supervisor_idx + 1, "Team Leader", "")
            else:
                # Keep existing data but move column right after Supervisor.
                team_leader_data = result_df[team_leader_col].copy()
                if team_leader_col != "Team Leader":
                    result_df = result_df.drop(columns=[team_leader_col])
                else:
                    result_df = result_df.drop(columns=["Team Leader"])
                supervisor_idx = result_df.columns.get_loc(supervisor_col)
                result_df.insert(supervisor_idx + 1, "Team Leader", team_leader_data)

        # Ensure Relationship column exists between Group Number and Category.
        group_number_col = None
        category_col = None
        for col in result_df.columns:
            col_norm = str(col).strip().lower().replace("_", " ")
            if col_norm == "group number":
                group_number_col = col
            elif col_norm == "category":
                category_col = col
        if group_number_col and category_col:
            relationship_col = None
            for col in result_df.columns:
                if str(col).strip().lower() == "relationship":
                    relationship_col = col
                    break

            group_idx = result_df.columns.get_loc(group_number_col)
            if relationship_col is None:
                # Place right after Group Number (i.e., before Category in typical layout).
                result_df.insert(group_idx + 1, "Relationship", "")
            else:
                rel_idx = result_df.columns.get_loc(relationship_col)
                if rel_idx != group_idx + 1:
                    relationship_data = result_df[relationship_col].copy()
                    if relationship_col != "Relationship":
                        result_df = result_df.drop(columns=[relationship_col])
                    else:
                        result_df = result_df.drop(columns=["Relationship"])
                    group_idx = result_df.columns.get_loc(group_number_col)
                    result_df.insert(group_idx + 1, "Relationship", relationship_data)

        # Set "Received date" to today's date for all output rows (MM/DD/YYYY).
        received_date_col = None
        for col in result_df.columns:
            col_norm = str(col).strip().lower().replace("_", " ")
            if col_norm == "received date":
                received_date_col = col
                break
        if received_date_col is None:
            for col in result_df.columns:
                col_norm = str(col).strip().lower().replace("_", " ")
                if "received" in col_norm and "date" in col_norm:
                    received_date_col = col
                    break
        if received_date_col is None:
            # If not present, create it as expected output field.
            result_df["Received date"] = ""
            received_date_col = "Received date"
        today_str = datetime.now().strftime("%m/%d/%Y")
        result_df[received_date_col] = today_str

        # Set "Remark" to Workable for all output rows.
        remark_col = None
        for col in result_df.columns:
            if str(col).strip().lower() == "remark":
                remark_col = col
                break
        if remark_col is None:
            result_df["Remark"] = ""
            remark_col = "Remark"
        result_df[remark_col] = "Workable"

        # Compare and populate insurance columns in Smart Assist file from Appointment Report
        matched_count = 0
        unmatched_patids = []  # Track unmatched PATIDs for debugging
        conversion_replaced_count = (
            0  # Track how many primary CONVERSION values were replaced
        )
        conversion_secondary_replaced_count = (
            0  # Track how many secondary CONVERSION values were replaced
        )
        fallback_to_conversion_count = 0
        secondary_to_primary_fallback_count = 0
        appointment_date_fallback_count = 0
        no_insurance_assigned_count = 0
        existing_smart_assist_patids = set()
        for idx, row in result_df.iterrows():
            patid_val = row[previous_patient_col]
            # Normalize patient ID for consistent matching
            patid = normalize_patient_id(patid_val)
            if patid:
                existing_smart_assist_patids.add(patid)

            if patid and patid in appointment_insurance_map:
                # Match found - Patient ID from Appointment Report matches PATID in Smart Assist
                # Copy insurance data FROM Appointment Report TO Smart Assist file
                # Format the insurance names before adding
                insurance_data = appointment_insurance_map[patid]
                primary_insurance_value = format_insurance_name(
                    insurance_data["primary"]
                )

                # Check if primary insurance contains "CONVERSION" (case-insensitive)
                if (
                    primary_insurance_value
                    and "conversion" in primary_insurance_value.lower()
                ):
                    # Try to replace with insurance from Conversion Report (File 2)
                    if patid in conversion_insurance_map:
                        primary_insurance_value = format_insurance_name(
                            conversion_insurance_map[patid]
                        )
                        conversion_replaced_count += 1
                    else:
                        # If no match found in Conversion Report, set to blank
                        primary_insurance_value = ""

                secondary_insurance_value = format_insurance_name(
                    insurance_data["secondary"]
                )

                # Check if secondary insurance contains "CONVERSION" (case-insensitive)
                if (
                    secondary_insurance_value
                    and "conversion" in secondary_insurance_value.lower()
                ):
                    # Try to replace with insurance from Conversion Report (File 2)
                    if patid in conversion_secondary_insurance_map:
                        secondary_insurance_value = format_insurance_name(
                            conversion_secondary_insurance_map[patid]
                        )
                        conversion_secondary_replaced_count += 1
                    else:
                        # If no match found in Conversion Report, set to blank
                        secondary_insurance_value = ""

                # Priority fallback for PRIMARY insurance:
                # Appointment value -> Conversion value -> "No Insurance"
                primary_missing_after_appointment = _is_missing_insurance(
                    primary_insurance_value
                )
                if primary_missing_after_appointment and patid in conversion_insurance_map:
                    primary_insurance_value = format_insurance_name(
                        conversion_insurance_map[patid]
                    )
                    if not _is_missing_insurance(primary_insurance_value):
                        fallback_to_conversion_count += 1
                # If conversion primary is empty but conversion secondary exists, use secondary
                # as primary to avoid false "No Insurance".
                if _is_missing_insurance(primary_insurance_value) and (
                    patid in conversion_secondary_insurance_map
                ):
                    primary_insurance_value = format_insurance_name(
                        conversion_secondary_insurance_map[patid]
                    )
                    if not _is_missing_insurance(primary_insurance_value):
                        secondary_to_primary_fallback_count += 1
                if _is_missing_insurance(primary_insurance_value):
                    primary_insurance_value = "No Insurance"
                    no_insurance_assigned_count += 1

                # Secondary fallback: if blank in appointment, prefer conversion value.
                if _is_missing_insurance(
                    secondary_insurance_value
                ) and patid in conversion_secondary_insurance_map:
                    secondary_insurance_value = format_insurance_name(
                        conversion_secondary_insurance_map[patid]
                    )

                result_df.at[idx, primary_col_name] = primary_insurance_value
                result_df.at[idx, secondary_col_name] = secondary_insurance_value
                if appointment_date_col_name:
                    current_appt_val = row.get(appointment_date_col_name, "")
                    current_appt_str = (
                        str(current_appt_val).strip() if pd.notna(current_appt_val) else ""
                    )
                    if (
                        current_appt_str in {"", "-", "nan", "NaT", "nat"}
                        and patid in conversion_appt_date_map
                    ):
                        result_df.at[idx, appointment_date_col_name] = conversion_appt_date_map[
                            patid
                        ]
                        appointment_date_fallback_count += 1
                matched_count += 1
            elif patid:
                # Strict Priority 1 flow when appointment insurance is unavailable:
                # Appointment (missing) -> Conversion -> "No Insurance"
                primary_insurance_value = ""
                secondary_insurance_value = ""

                if patid in conversion_insurance_map:
                    primary_insurance_value = format_insurance_name(
                        conversion_insurance_map[patid]
                    )
                    if not _is_missing_insurance(primary_insurance_value):
                        fallback_to_conversion_count += 1
                if patid in conversion_secondary_insurance_map:
                    secondary_insurance_value = format_insurance_name(
                        conversion_secondary_insurance_map[patid]
                    )
                if _is_missing_insurance(primary_insurance_value) and (
                    patid in conversion_secondary_insurance_map
                ):
                    primary_insurance_value = format_insurance_name(
                        conversion_secondary_insurance_map[patid]
                    )
                    if not _is_missing_insurance(primary_insurance_value):
                        secondary_to_primary_fallback_count += 1
                if _is_missing_insurance(primary_insurance_value):
                    primary_insurance_value = "No Insurance"
                    no_insurance_assigned_count += 1

                result_df.at[idx, primary_col_name] = primary_insurance_value
                result_df.at[idx, secondary_col_name] = secondary_insurance_value
                if appointment_date_col_name:
                    current_appt_val = row.get(appointment_date_col_name, "")
                    current_appt_str = (
                        str(current_appt_val).strip() if pd.notna(current_appt_val) else ""
                    )
                    if (
                        current_appt_str in {"", "-", "nan", "NaT", "nat"}
                        and patid in conversion_appt_date_map
                    ):
                        result_df.at[idx, appointment_date_col_name] = conversion_appt_date_map[
                            patid
                        ]
                        appointment_date_fallback_count += 1

                # Track unmatched PATIDs (limit to first 10 for display)
                if len(unmatched_patids) < 10:
                    unmatched_patids.append(str(patid_val))

        # Priority 2: append patients present in Conversion Report but missing from Smart Assist output.
        appended_from_conversion_count = 0
        skipped_not_eligible_count = 0
        if conversion_row_map:
            # Build flexible conversion->result column mapping.
            result_col_by_norm = {
                str(col).strip().lower().replace("_", " "): col for col in result_df.columns
            }
            for patid, conversion_row in conversion_row_map.items():
                if patid in existing_smart_assist_patids:
                    continue

                # Skip terminated patients from Conversion Report.
                conversion_status_value = ""
                for conv_col in conversion_row.index:
                    norm_conv_col = str(conv_col).strip().lower().replace("_", " ")
                    if norm_conv_col == "status":
                        raw_status = conversion_row[conv_col]
                        if pd.notna(raw_status):
                            conversion_status_value = str(raw_status).strip()
                        break
                if conversion_status_value.lower() == "not eligible":
                    skipped_not_eligible_count += 1
                    continue

                new_row = {col: "" for col in result_df.columns}
                new_row[previous_patient_col] = patid

                # Populate all matching columns from conversion row where names align.
                for conv_col in conversion_row.index:
                    norm_conv_col = str(conv_col).strip().lower().replace("_", " ")
                    result_col = result_col_by_norm.get(norm_conv_col)
                    if not result_col:
                        continue
                    conv_val = conversion_row[conv_col]
                    if pd.notna(conv_val):
                        new_row[result_col] = conv_val

                # Ensure insurance columns respect fallback logic.
                primary_from_conversion = format_insurance_name(
                    conversion_insurance_map.get(patid, "")
                )
                secondary_from_conversion = format_insurance_name(
                    conversion_secondary_insurance_map.get(patid, "")
                )
                if _is_missing_insurance(primary_from_conversion) and not _is_missing_insurance(
                    secondary_from_conversion
                ):
                    primary_from_conversion = secondary_from_conversion
                    secondary_to_primary_fallback_count += 1
                if _is_missing_insurance(primary_from_conversion):
                    primary_from_conversion = "No Insurance"
                    no_insurance_assigned_count += 1
                else:
                    fallback_to_conversion_count += 1

                new_row[primary_col_name] = primary_from_conversion
                new_row[secondary_col_name] = secondary_from_conversion
                # Mark rows appended from Conversion file.
                source_col = None
                for col in result_df.columns:
                    if str(col).strip().lower() == "source":
                        source_col = col
                        break
                if source_col:
                    new_row[source_col] = "Conversion"
                if appointment_date_col_name and patid in conversion_appt_date_map:
                    existing_new_appt = str(new_row.get(appointment_date_col_name, "")).strip()
                    if existing_new_appt in {"", "-", "nan", "NaT", "nat"}:
                        new_row[appointment_date_col_name] = conversion_appt_date_map[patid]
                        appointment_date_fallback_count += 1

                result_df = pd.concat([result_df, pd.DataFrame([new_row])], ignore_index=True)
                existing_smart_assist_patids.add(patid)
                appended_from_conversion_count += 1

        # Trace + repair pass:
        # If conversion has insurance for a patient but output primary is still No Insurance,
        # backfill primary from conversion and report any remaining IDs.
        repaired_no_ins_with_conversion_count = 0
        conversion_has_any_insurance_ids = set(conversion_insurance_map.keys()) | set(
            conversion_secondary_insurance_map.keys()
        )
        for idx, row in result_df.iterrows():
            patid = normalize_patient_id(row.get(previous_patient_col))
            if not patid or patid not in conversion_has_any_insurance_ids:
                continue

            current_primary = row.get(primary_col_name, "")
            if str(current_primary).strip().lower().startswith("no ins"):
                replacement_primary = format_insurance_name(
                    conversion_insurance_map.get(patid, "")
                )
                if _is_missing_insurance(replacement_primary):
                    replacement_primary = format_insurance_name(
                        conversion_secondary_insurance_map.get(patid, "")
                    )
                if not _is_missing_insurance(replacement_primary) and not str(
                    replacement_primary
                ).strip().lower().startswith("no ins"):
                    result_df.at[idx, primary_col_name] = replacement_primary
                    repaired_no_ins_with_conversion_count += 1

        still_no_ins_with_conversion_ids = []
        for _, row in result_df.iterrows():
            patid = normalize_patient_id(row.get(previous_patient_col))
            if not patid or patid not in conversion_has_any_insurance_ids:
                continue
            current_primary = row.get(primary_col_name, "")
            if str(current_primary).strip().lower().startswith("no ins"):
                if len(still_no_ins_with_conversion_ids) < 15:
                    still_no_ins_with_conversion_ids.append(str(patid))

        # Count statistics
        total_patients = len(result_df)
        not_matched_patients = total_patients - matched_count

        # Generate result message
        columns_info = ""
        if columns_added:
            columns_info = f"\n⚠️ Note: The following columns were added to Smart Assist file (with empty values): {', '.join(columns_added)}"

        # Add debugging info for unmatched records
        unmatched_info = ""
        if unmatched_patids and not_matched_patients > 0:
            unmatched_info = f"\n\n🔍 Sample unmatched PATIDs from Smart Assist (first 10): {', '.join(unmatched_patids)}"
            unmatched_info += f"\n💡 Tip: Check if these Patient IDs exist in the Appointment Report file with the same values."

        # Build conversion replacement info
        conversion_info = ""
        if (
            conversion_replaced_count > 0
            or conversion_secondary_replaced_count > 0
            or fallback_to_conversion_count > 0
            or appended_from_conversion_count > 0
            or no_insurance_assigned_count > 0
        ):
            conversion_info_parts = []
            if conversion_replaced_count > 0:
                conversion_info_parts.append(f"Primary: {conversion_replaced_count}")
            if conversion_secondary_replaced_count > 0:
                conversion_info_parts.append(
                    f"Secondary: {conversion_secondary_replaced_count}"
                )
            if conversion_info_parts:
                conversion_info += f"\n- CONVERSION values replaced with Conversion Report insurance ({', '.join(conversion_info_parts)})"
            if fallback_to_conversion_count > 0:
                conversion_info += f"\n- Blank/missing Appointment primary insurance filled from Conversion Report: {fallback_to_conversion_count}"
            if secondary_to_primary_fallback_count > 0:
                conversion_info += f"\n- Primary filled from Conversion secondary insurance: {secondary_to_primary_fallback_count}"
            if appended_from_conversion_count > 0:
                conversion_info += f"\n- Conversion-only patients appended to Smart Assist output: {appended_from_conversion_count}"
            if skipped_not_eligible_count > 0:
                conversion_info += f"\n- Conversion-only patients skipped (Status = Not Eligible): {skipped_not_eligible_count}"
            if appointment_date_fallback_count > 0:
                conversion_info += f"\n- Missing Appointment Date filled from Conversion 'Appt Date': {appointment_date_fallback_count}"
            if repaired_no_ins_with_conversion_count > 0:
                conversion_info += f"\n- No-Insurance rows auto-repaired using Conversion insurance: {repaired_no_ins_with_conversion_count}"
            if still_no_ins_with_conversion_ids:
                conversion_info += f"\n- ⚠️ Still No Insurance despite Conversion insurance (sample IDs): {', '.join(still_no_ins_with_conversion_ids)}"
            if no_insurance_assigned_count > 0:
                conversion_info += f"\n- 'No Insurance' assigned only when missing in both reports: {no_insurance_assigned_count}"

        result_message = f"""✅ Comparison completed successfully!

📊 Statistics:
- Total records in Smart Assist file: {total_patients}
- Records matched with Appointment report: {matched_count}
- Records not matched: {not_matched_patients}
- Match rate: {(matched_count/total_patients*100):.1f}%{conversion_info}

📋 Columns used:
- Appointment report (Raw file): "{raw_patient_col}"
  - Primary Insurance: {appointment_primary_col if appointment_primary_col else "❌ Not found - will use empty values"}
  - Secondary Insurance: {appointment_secondary_col if appointment_secondary_col else "❌ Not found - will use empty values"}
- Smart Assist file (Previous file): "{previous_patient_col}"
  - Insurance columns: "{primary_ins_col}", "{secondary_ins_col}"{columns_info}
  
📊 Matching details:
- Total Patient IDs in Appointment Report: {len(appointment_insurance_map)}
- Records in Smart Assist: {total_patients}
- Successful matches: {matched_count}{unmatched_info}

📋 Result file:
- Based on Smart Assist file
- "Dental Primary Ins Carr" - populated from Appointment Report for matched records
- "Dental Secondary Ins Carr" - populated from Appointment Report for matched records
- Missing Appointment insurance falls back to Conversion Report first, then "No Insurance"
- Conversion-only patients are appended with mapped details
{f'- "CONVERSION" values replaced with insurance from Conversion Report (Primary: {conversion_replaced_count}, Secondary: {conversion_secondary_replaced_count})' if (conversion_replaced_count > 0 or conversion_secondary_replaced_count > 0) else ''}

💾 Ready to download the result file!"""

        return result_message, result_df

    except Exception as e:
        return f"❌ Error during comparison: {str(e)}", None


@app.route("/")
def root():
    if imagen_row_form.has_form_query(request.args):
        return imagen_row_form.render_page(imagen_row_form.values_from_query(request.args))
    return redirect("/comparison")


# The Imagen Row Form and the NH Dental Form share every route; the address
# decides which carriers a page has.
@app.route('/<any("imagen-row", "nh-dental"):page>')
def imagen_row_page(page):
    return imagen_row_form.render_page(
        imagen_row_form.values_from_query(request.args), page=imagen_row_form.FORM_PAGES[page]
    )


@app.route('/<any("imagen-row", "nh-dental"):page>/extract-pdf', methods=["POST"])
def imagen_row_extract_pdf(page):
    pdf = request.files.get("pdf")
    if not pdf or not (pdf.filename or "").strip():
        return jsonify({"error": "Please upload a PDF"}), 400
    filename = (pdf.filename or "").lower()
    if not filename.endswith(".pdf"):
        return jsonify({"error": "Please upload a PDF"}), 400
    current = imagen_row_form.values_from_form(request.form)
    link_payer = imagen_row_form.payer_named_on_the_link(
        request.form, current.get("pms_payer")
    )
    name_error = imagen_row_form.upload_pdf_name_error(
        pdf.filename,
        current.get("patient_name"),
        link_payer,
    )
    if name_error:
        return jsonify({"error": name_error}), 400
    source = imagen_row_form.pdf_source_from_form(
        request.form, imagen_row_form.FORM_PAGES[page]
    )
    if not source:
        return jsonify({"error": "Select a PDF source before uploading."}), 400
    imagen_row_form.normalize_network_status(current, source)
    network = imagen_row_form.network_choice(current.get("provider_network_status"))
    if imagen_row_form.mapped_source_needs_network(source) and not network:
        return jsonify(
            {"error": "Fill Provider Network Status with In or Out before uploading the PDF."}
        ), 400
    patient = imagen_row_form.patient_from_upload(
        pdf.filename, current.get("patient_name"), current.get("patient_dob")
    )
    reader = imagen_row_form.pdf_reader_for_source(source, network, patient)
    try:
        text, extracted = reader(pdf.read())
    except Exception as exc:
        return jsonify({"error": f"Could not read PDF: {exc}"}), 400
    if not str(text or "").strip() and not extracted:
        return jsonify({"error": "No text found in PDF. Fill the form manually."}), 400
    plan_notes = extracted.pop("_plan_notes", [])
    filled, updates = imagen_row_form.fill_missing_fields(current, extracted)
    pdf_payer = extracted.pop("_denticon_carrier_payer", "")
    patient_notice = extracted.pop("_patient_notice", "")
    return jsonify(
        {
            "values": filled,
            "updated": imagen_row_form.updated_field_labels(updates),
            "plan_notes": plan_notes,
            "pms_payer_notice": imagen_row_form.pms_payer_pdf_notice(
                link_payer,
                pdf_payer,
                source,
            ),
            "patient_notice": patient_notice,
        }
    )


def _imagen_row_posted_values(page):
    values = imagen_row_form.apply_plan_notes_from_form(
        imagen_row_form.values_from_form(request.form),
        request.form,
    )
    source = imagen_row_form.pdf_source_from_form(
        request.form, imagen_row_form.FORM_PAGES[page]
    )
    imagen_row_form.normalize_network_status(values, source)
    return values, source


def _imagen_row_pdf_response(page, as_attachment, variant="bv"):
    values, source = _imagen_row_posted_values(page)
    missing = (
        imagen_row_form.missing_ev_fields(values, source)
        if variant == "ev"
        else imagen_row_form.missing_required_fields(values)
    )
    if missing:
        return (
            jsonify(
                {
                    "error": "Fill missing fields first: " + ", ".join(missing)
                }
            ),
            400,
        )
    pdf_bytes = imagen_row_form.build_output_pdf_bytes(
        values, variant=variant, source=source
    )
    download_name = imagen_row_form.output_pdf_download_name(values, variant, source)
    return send_file(
        io.BytesIO(pdf_bytes),
        mimetype="application/pdf",
        as_attachment=as_attachment,
        download_name=download_name,
    )


@app.route('/<any("imagen-row", "nh-dental"):page>/preview', methods=["POST"])
def imagen_row_preview(page):
    return _imagen_row_pdf_response(page, as_attachment=False)


@app.route('/<any("imagen-row", "nh-dental"):page>/process', methods=["POST"])
def imagen_row_process(page):
    return _imagen_row_pdf_response(page, as_attachment=True)


@app.route('/<any("imagen-row", "nh-dental"):page>/process-ev', methods=["POST"])
def imagen_row_process_ev(page):
    return _imagen_row_pdf_response(page, as_attachment=True, variant="ev")


@app.route('/<any("imagen-row", "nh-dental"):page>/plan-build', methods=["POST"])
def imagen_row_plan_build(page):
    values, source = _imagen_row_posted_values(page)
    if not values.get("patient_name"):
        return jsonify({"error": "Fill Patient Name first."}), 400
    return send_file(
        io.BytesIO(plan_build_text(values).encode("utf-8")),
        mimetype="text/plain",
        as_attachment=True,
        download_name=imagen_row_form.plan_build_download_name(values, source),
    )


@app.route("/comparison")
def comparison_index():
    global raw_data, previous_data, raw_filename, previous_filename, comparison_result
    global merge_file1_data, merge_file2_data, merge_file1_filename, merge_file2_filename, merge_result
    global conversion_data, conversion_filename, conversion_result
    global insurance_formatting_data, insurance_formatting_filename, insurance_formatting_result, insurance_formatting_output
    global remarks_appointments_data, remarks_excel_data, remarks_appointments_filename, remarks_remarks_filename, remarks_result, remarks_updated_count
    global appointment_report_data, appointment_report_filename, appointment_report_result, appointment_report_output
    global smart_assist_data, smart_assist_filename, smart_assist_result, smart_assist_output
    global consolidate_master_data, consolidate_daily_data, consolidate_master_filename, consolidate_daily_filename, consolidate_result, consolidate_output
    global reallocation_consolidate_data, reallocation_blank_data, reallocation_consolidate_filename, reallocation_blank_filename, reallocation_result, reallocation_output, reallocation_merged_data, reallocation_available_remarks, reallocation_selected_remarks, reallocation_available_agents, reallocation_selected_agents
    global general_primary_data, general_main_data, general_primary_filename, general_main_filename, general_comparison_result, general_comparison_output, general_comparison_updated_data
    global data_cleanser_data, data_cleanser_filename, data_cleanser_result, data_cleanser_output, data_cleanser_processed_data
    global remove_dup_data, remove_dup_filename, remove_dup_result, remove_dup_output, remove_dup_processed_data
    global agent_remark_transfer_data, agent_remark_transfer_filename, agent_remark_transfer_result, agent_remark_transfer_output, agent_remark_transfer_processed_data
    global ev_allocation_files, ev_allocation_result, ev_allocation_output, ev_allocation_output_filename
    global mab_step1_files, mab_result, mab_output, mab_step1_selected_sheets, mab_step1_unique_appointment_dates, mab_step1_excluded_appointment_dates, mab_step1_unique_remarks, mab_step1_excluded_remarks, mab_step1_work_done_data
    global mab_step2_files, mab_step2_selected_sheets, mab_step2_filter_by, mab_step2_unique_filter_values, mab_step2_selected_filter_values, mab_step2_master_data, mab_step2_result, mab_step2_output
    global mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data, mab_step3_primary_sheet_name
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    global mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data
    global airpay_result
    global airpay_step1_data, airpay_step1_filename, airpay_step1_result
    global airpay_step2_data, airpay_step2_filename, airpay_step2_result
    global airpay_step3_data, airpay_step3_filename, airpay_step3_result
    global airpay_step4_data, airpay_step4_filename, airpay_step4_result
    global airpay_eligible_data
    global airpay_step5_day_filename, airpay_step5_night_filename
    global airpay_step5_data, airpay_step5_result
    global airpay_step6_data, airpay_step6_filename, airpay_step6_result
    global airpay_before_allocation_data, airpay_before_allocation_result

    # Get the active tab from URL parameter
    active_tab = request.args.get("tab", "comparison")

    return render_template_string(
        HTML_TEMPLATE,
        raw_data=raw_data,
        previous_data=previous_data,
        raw_filename=raw_filename,
        previous_filename=previous_filename,
        comparison_result=comparison_result,
        merge_file1_data=merge_file1_data,
        merge_file2_data=merge_file2_data,
        merge_file1_filename=merge_file1_filename,
        merge_file2_filename=merge_file2_filename,
        merge_result=merge_result,
        conversion_data=conversion_data,
        conversion_filename=conversion_filename,
        conversion_result=conversion_result,
        insurance_formatting_data=insurance_formatting_data,
        insurance_formatting_filename=insurance_formatting_filename,
        insurance_formatting_result=insurance_formatting_result,
        insurance_formatting_output=insurance_formatting_output,
        remarks_appointments_data=remarks_appointments_data,
        remarks_excel_data=remarks_excel_data,
        remarks_appointments_filename=remarks_appointments_filename,
        remarks_remarks_filename=remarks_remarks_filename,
        remarks_result=remarks_result,
        remarks_updated_count=remarks_updated_count,
        appointment_report_data=appointment_report_data,
        appointment_report_filename=appointment_report_filename,
        appointment_report_result=appointment_report_result,
        appointment_report_output=appointment_report_output,
        smart_assist_data=smart_assist_data,
        smart_assist_filename=smart_assist_filename,
        smart_assist_result=smart_assist_result,
        smart_assist_output=smart_assist_output,
        consolidate_master_data=consolidate_master_data,
        consolidate_daily_data=consolidate_daily_data,
        consolidate_master_filename=consolidate_master_filename,
        consolidate_daily_filename=consolidate_daily_filename,
        consolidate_result=consolidate_result,
        consolidate_output=consolidate_output,
        reallocation_consolidate_data=reallocation_consolidate_data,
        reallocation_blank_data=reallocation_blank_data,
        reallocation_consolidate_filename=reallocation_consolidate_filename,
        reallocation_blank_filename=reallocation_blank_filename,
        reallocation_result=reallocation_result,
        reallocation_output=reallocation_output,
        reallocation_merged_data=reallocation_merged_data,
        reallocation_available_remarks=reallocation_available_remarks,
        reallocation_selected_remarks=reallocation_selected_remarks,
        reallocation_available_agents=reallocation_available_agents,
        reallocation_selected_agents=reallocation_selected_agents,
        general_primary_data=general_primary_data,
        general_main_data=general_main_data,
        general_primary_filename=general_primary_filename,
        general_main_filename=general_main_filename,
        general_comparison_result=general_comparison_result,
        general_comparison_output=general_comparison_output,
        general_comparison_updated_data=general_comparison_updated_data,
        data_cleanser_data=data_cleanser_data,
        data_cleanser_filename=data_cleanser_filename,
        data_cleanser_result=data_cleanser_result,
        data_cleanser_output=data_cleanser_output,
        data_cleanser_processed_data=data_cleanser_processed_data,
        remove_dup_data=remove_dup_data,
        remove_dup_filename=remove_dup_filename,
        remove_dup_result=remove_dup_result,
        remove_dup_output=remove_dup_output,
        remove_dup_processed_data=remove_dup_processed_data,
        agent_remark_transfer_data=agent_remark_transfer_data,
        agent_remark_transfer_filename=agent_remark_transfer_filename,
        agent_remark_transfer_result=agent_remark_transfer_result,
        agent_remark_transfer_output=agent_remark_transfer_output,
        agent_remark_transfer_processed_data=agent_remark_transfer_processed_data,
        mab_step1_files=mab_step1_files,
        mab_result=mab_result,
        mab_output=mab_output,
        mab_step1_selected_sheets=mab_step1_selected_sheets,
        mab_step1_unique_appointment_dates=mab_step1_unique_appointment_dates,
        mab_step1_excluded_appointment_dates=mab_step1_excluded_appointment_dates,
        mab_step1_unique_remarks=mab_step1_unique_remarks,
        mab_step1_excluded_remarks=mab_step1_excluded_remarks,
        mab_step1_work_done_data=mab_step1_work_done_data,
        mab_step2_files=mab_step2_files,
        mab_step2_selected_sheets=mab_step2_selected_sheets,
        mab_step2_filter_by=mab_step2_filter_by,
        mab_step2_unique_filter_values=mab_step2_unique_filter_values,
        mab_step2_selected_filter_values=mab_step2_selected_filter_values,
        mab_step2_master_data=mab_step2_master_data,
        mab_step2_result=mab_step2_result,
        mab_step2_output=mab_step2_output,
        mab_step3_comparison_file=mab_step3_comparison_file,
        mab_step3_result=mab_step3_result,
        mab_step3_output=mab_step3_output,
        mab_step3_merged_data=mab_step3_merged_data,
        mab_step3_primary_sheet_name=mab_step3_primary_sheet_name,
        mab_step4_result=mab_step4_result,
        mab_step4_output=mab_step4_output,
        mab_step4_final_data=mab_step4_final_data,
        airpay_result=airpay_result,
        airpay_step1_data=airpay_step1_data,
        airpay_step1_filename=airpay_step1_filename,
        airpay_step1_result=airpay_step1_result,
        airpay_step2_data=airpay_step2_data,
        airpay_step2_filename=airpay_step2_filename,
        airpay_step2_result=airpay_step2_result,
        airpay_step3_data=airpay_step3_data,
        airpay_step3_filename=airpay_step3_filename,
        airpay_step3_result=airpay_step3_result,
        airpay_step4_data=airpay_step4_data,
        airpay_step4_filename=airpay_step4_filename,
        airpay_step4_result=airpay_step4_result,
        airpay_eligible_data=airpay_eligible_data,
        airpay_step5_day_filename=airpay_step5_day_filename,
        airpay_step5_night_filename=airpay_step5_night_filename,
        airpay_step5_data=airpay_step5_data,
        airpay_step5_result=airpay_step5_result,
        airpay_step6_data=airpay_step6_data,
        airpay_step6_filename=airpay_step6_filename,
        airpay_step6_result=airpay_step6_result,
        airpay_before_allocation_data=airpay_before_allocation_data,
        airpay_before_allocation_result=airpay_before_allocation_result,
        ev_allocation_files=ev_allocation_files,
        ev_allocation_result=ev_allocation_result,
        ev_allocation_output_filename=ev_allocation_output_filename
        or "ev_allocation_report.xlsx",
        ev_allocation_has_output=(ev_allocation_output is not None),
        ev_allocation_output_columns=EV_ALLOCATION_OUTPUT_COLUMNS,
        dental_bv_output_columns=DENTAL_BV_OUTPUT_COLUMNS,
        dental_bv_result_step1=dental_bv_result_step1,
        dental_bv_result_step2=dental_bv_result_step2,
        dental_bv_result_step3=dental_bv_result_step3,
        dental_bv_has_step1_output=(dental_bv_step1_output is not None),
        dental_bv_has_step2_output=(dental_bv_step2_output is not None),
        dental_bv_has_step3_output=(dental_bv_step3_output is not None),
        dental_bv_has_final_output=(dental_bv_final_output is not None),
        apt_data=apt_data,
        apt_filename=apt_filename,
        apt_selected_sheet=apt_selected_sheet,
        apt_sheet_columns=apt_sheet_columns,
        apt_agent_col=apt_agent_col,
        apt_date_col=apt_date_col,
        apt_remark_values=apt_remark_values,
        apt_result=apt_result,
        apt_has_output=(apt_output is not None),
        nh_data=nh_data,
        nh_filename=nh_filename,
        nh_selected_sheet=nh_selected_sheet,
        nh_remark_values=nh_remark_values,
        nh_filtered_df=nh_filtered_df,
        nh_step2_files=nh_step2_files,
        nh_file2_filename=nh_file2_filename,
        nh_result=nh_result,
        nh_output=nh_output,
        active_tab=active_tab,
    )


def normalize_column_name(col_name):
    """Normalize column names for flexible matching (e.g., 'PAT ID' = 'Patient ID')"""
    if pd.isna(col_name):
        return ""
    col_str = str(col_name).strip().lower()
    # Remove extra spaces and special characters
    col_str = re.sub(r"\s+", " ", col_str)
    # Common variations
    col_str = col_str.replace("pat id", "patient id")
    col_str = col_str.replace("patid", "patient id")
    col_str = col_str.replace("pid", "patient id")
    return col_str


def find_matching_column(col_name, target_columns):
    """Find a matching column in target_columns using flexible matching"""
    normalized_col = normalize_column_name(col_name)
    for target_col in target_columns:
        normalized_target = normalize_column_name(target_col)
        if normalized_col == normalized_target:
            return target_col
    return None


def merge_dataframes_by_columns(df1, df2):
    """Merge two dataframes by matching columns flexibly"""
    if df1.empty and df2.empty:
        return pd.DataFrame()
    if df1.empty:
        return df2.copy()
    if df2.empty:
        return df1.copy()

    # Create a mapping of df1 columns to df2 columns
    column_mapping = {}
    df1_cols = list(df1.columns)
    df2_cols = list(df2.columns)

    # Find matching columns
    for col1 in df1_cols:
        matching_col = find_matching_column(col1, df2_cols)
        if matching_col:
            column_mapping[col1] = matching_col

    # Rename df2 columns to match df1 columns where there's a match
    df2_renamed = df2.copy()
    rename_dict = {}
    for col1, col2 in column_mapping.items():
        if col2 in df2_renamed.columns:
            rename_dict[col2] = col1

    df2_renamed = df2_renamed.rename(columns=rename_dict)

    # Get all unique columns from both dataframes
    all_columns = list(set(df1.columns.tolist() + df2_renamed.columns.tolist()))

    # Ensure both dataframes have all columns (fill missing with NaN)
    for col in all_columns:
        if col not in df1.columns:
            df1[col] = None
        if col not in df2_renamed.columns:
            df2_renamed[col] = None

    # Reorder columns to match df1's order, then add any extra columns from df2
    ordered_cols = list(df1.columns) + [
        col for col in df2_renamed.columns if col not in df1.columns
    ]
    df1 = df1[ordered_cols]
    df2_renamed = df2_renamed[ordered_cols]

    # Concatenate the dataframes
    merged_df = pd.concat([df1, df2_renamed], ignore_index=True)

    return merged_df


def _filter_not_eligible_rows(df):
    """Remove rows where any status-like column indicates Not Eligible."""
    if df is None or df.empty:
        return df

    # Be tolerant to variants like "Status", "Patient Status", "Appt_Status", etc.
    status_like_cols = []
    for col in df.columns:
        col_norm = str(col).strip().lower().replace("_", " ")
        if "status" in col_norm:
            status_like_cols.append(col)

    if not status_like_cols:
        return df

    # Exclude rows that contain "not eligible" in any status-like column.
    exclude_mask = pd.Series(False, index=df.index)
    for status_col in status_like_cols:
        status_series = (
            df[status_col]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.lower()
            .str.replace(r"\s+", " ", regex=True)
        )
        exclude_mask = exclude_mask | status_series.str.contains(
            r"\bnot\s*eligible\b", regex=True, na=False
        )

    return df[~exclude_mask].copy()


@app.route("/upload_merge_file1", methods=["POST"])
def upload_merge_file1():
    global merge_file1_data, merge_file1_filename, merge_result

    if "file" not in request.files:
        merge_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=comparison")

    file = request.files["file"]
    if file.filename == "":
        merge_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=comparison")

    try:
        filename = secure_filename(file.filename)
        file.seek(0)
        merge_file1_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets
        cleaned_data = {}
        for sheet_name, df in merge_file1_data.items():
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
        merge_file1_data = cleaned_data

        merge_file1_filename = filename
        merge_result = f"✅ File 1 uploaded successfully! Loaded {len(merge_file1_data)} sheets: {', '.join(list(merge_file1_data.keys()))}"
        return redirect("/comparison?tab=comparison")

    except Exception as e:
        merge_result = f"❌ Error uploading File 1: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/upload_merge_file2", methods=["POST"])
def upload_merge_file2():
    global merge_file2_data, merge_file2_filename, merge_result

    if "file" not in request.files:
        merge_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=comparison")

    file = request.files["file"]
    if file.filename == "":
        merge_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=comparison")

    try:
        filename = secure_filename(file.filename)
        file.seek(0)
        merge_file2_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets
        cleaned_data = {}
        for sheet_name, df in merge_file2_data.items():
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
        merge_file2_data = cleaned_data

        merge_file2_filename = filename
        merge_result = f"✅ File 2 uploaded successfully! Loaded {len(merge_file2_data)} sheets: {', '.join(list(merge_file2_data.keys()))}"
        return redirect("/comparison?tab=comparison")

    except Exception as e:
        merge_result = f"❌ Error uploading File 2: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/merge_files", methods=["POST"])
def merge_files():
    global merge_file1_data, merge_file2_data, raw_data, raw_filename, merge_result

    if not merge_file1_data or not merge_file2_data:
        merge_result = "❌ Error: Please upload both files first"
        return redirect("/comparison?tab=comparison")

    try:
        merged_sheets = {}
        merge_summary = []

        # Separate Zero ID sheets from other sheets
        zero_id_sheets = []
        other_sheets = []

        # Get all unique sheet names from both files
        all_sheet_names = set(
            list(merge_file1_data.keys()) + list(merge_file2_data.keys())
        )

        for sheet_name in all_sheet_names:
            if sheet_name.lower().strip() == "zero id":
                zero_id_sheets.append(sheet_name)
            else:
                other_sheets.append(sheet_name)

        # Merge all non-Zero ID sheets into one single dataframe
        all_merged_dataframes = []
        total_rows_before = 0
        total_not_eligible_removed = 0

        for sheet_name in other_sheets:
            df1 = merge_file1_data.get(sheet_name, pd.DataFrame())
            df2 = merge_file2_data.get(sheet_name, pd.DataFrame())

            # Merge the dataframes by matching columns
            merged_df = merge_dataframes_by_columns(df1, df2)
            rows_before_filter = len(merged_df)
            merged_df = _filter_not_eligible_rows(merged_df)
            rows_removed = rows_before_filter - len(merged_df)
            total_not_eligible_removed += rows_removed

            if not merged_df.empty:
                all_merged_dataframes.append(merged_df)
                rows_before = len(df1) + len(df2)
                total_rows_before += rows_before
                detail = f"Sheet '{sheet_name}': {len(df1)} + {len(df2)} rows"
                if rows_removed > 0:
                    detail += f" (removed {rows_removed} Not Eligible)"
                merge_summary.append(detail)

        # Combine all merged dataframes into one
        if all_merged_dataframes:
            main_merged_df = pd.concat(all_merged_dataframes, ignore_index=True)
            merged_sheets["Merged Data"] = main_merged_df
            merge_summary.append(
                f"\nTotal merged: {total_rows_before} rows → {len(main_merged_df)} rows in single 'Merged Data' sheet"
            )
        else:
            merged_sheets["Merged Data"] = pd.DataFrame()
            merge_summary.append("No data to merge (all sheets were empty)")

        # Handle Zero ID sheets separately (keep them as separate sheets)
        for sheet_name in zero_id_sheets:
            df1 = merge_file1_data.get(sheet_name, pd.DataFrame())
            df2 = merge_file2_data.get(sheet_name, pd.DataFrame())

            # Merge Zero ID sheets together
            merged_zero_id = merge_dataframes_by_columns(df1, df2)
            zero_before_filter = len(merged_zero_id)
            merged_zero_id = _filter_not_eligible_rows(merged_zero_id)
            zero_rows_removed = zero_before_filter - len(merged_zero_id)
            total_not_eligible_removed += zero_rows_removed
            merged_sheets[sheet_name] = merged_zero_id

            rows_before = len(df1) + len(df2)
            rows_after = len(merged_zero_id)
            zero_detail = (
                f"Sheet '{sheet_name}': {len(df1)} + {len(df2)} rows → {rows_after} rows (kept separate)"
            )
            if zero_rows_removed > 0:
                zero_detail += f" (removed {zero_rows_removed} Not Eligible)"
            merge_summary.append(zero_detail)

        # Store merged result as raw_data (Appointment Report)
        raw_data = merged_sheets
        raw_filename = f"Merged Appointment Report ({merge_file1_filename} + {merge_file2_filename})"

        summary_text = "\n".join(merge_summary)
        merge_result = f"✅ Files merged successfully! Merged Appointment Report created with {len(merged_sheets)} sheet(s).\n🧹 Removed 'Not Eligible' rows in Step 1: {total_not_eligible_removed}\n\n{summary_text}"

        return redirect("/comparison?tab=comparison")

    except Exception as e:
        merge_result = f"❌ Error merging files: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/upload_raw", methods=["POST"])
def upload_raw_file():
    global raw_data, raw_filename, comparison_result

    if "file" not in request.files:
        comparison_result = "❌ Error: No file provided"
        return redirect("/comparison")

    file = request.files["file"]
    if file.filename == "":
        comparison_result = "❌ Error: No file selected"
        return redirect("/comparison")

    try:
        # Get filename without saving to disk
        filename = secure_filename(file.filename)

        # Read Excel file directly from memory (no disk storage)
        file.seek(0)  # Reset file pointer to beginning
        raw_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets
        cleaned_data = {}
        for sheet_name, df in raw_data.items():
            # Convert column names to strings first, then remove columns that start with "Unnamed:"
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
        raw_data = cleaned_data

        raw_filename = filename

        comparison_result = f"✅ Appointment Report uploaded successfully! Loaded {len(raw_data)} sheets: {', '.join(list(raw_data.keys()))}"
        return redirect("/comparison?tab=comparison")

    except Exception as e:
        comparison_result = f"❌ Error uploading Appointment Report: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/upload_previous", methods=["POST"])
def upload_previous_file():
    global previous_data, previous_filename, comparison_result

    if "file" not in request.files:
        comparison_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=comparison")

    file = request.files["file"]
    if file.filename == "":
        comparison_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=comparison")

    try:
        # Get filename without saving to disk
        filename = secure_filename(file.filename)

        # Read Excel file directly from memory (no disk storage)
        file.seek(0)  # Reset file pointer to beginning
        previous_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets
        cleaned_data = {}
        for sheet_name, df in previous_data.items():
            # Convert column names to strings first, then remove columns that start with "Unnamed:"
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
        previous_data = cleaned_data

        previous_filename = filename

        comparison_result = f"✅ Smart Assist file uploaded successfully! Loaded {len(previous_data)} sheets: {', '.join(list(previous_data.keys()))}"
        return redirect("/comparison?tab=comparison")

    except Exception as e:
        comparison_result = f"❌ Error uploading Smart Assist file: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/compare", methods=["POST"])
def compare_files():
    global raw_data, previous_data, comparison_result

    if not raw_data or not previous_data:
        comparison_result = "❌ Error: Please upload both files first"
        return redirect("/comparison?tab=comparison")

    raw_sheet = request.form.get("raw_sheet")
    previous_sheet = request.form.get("previous_sheet")

    if not raw_sheet or not previous_sheet:
        comparison_result = "❌ Error: Please select sheets for both files"
        return redirect("/comparison?tab=comparison")

    try:
        # Get the selected sheets
        raw_df = raw_data[raw_sheet]
        previous_df = previous_data[previous_sheet]

        # Perform comparison
        result_message, result_df = compare_patient_names(raw_df, previous_df)

        if result_df is not None:
            # Store the result for download
            comparison_result = result_message
            # Update the previous_data with the result (result is based on Smart Assist file)
            previous_data[previous_sheet] = result_df
        else:
            comparison_result = result_message

        return redirect("/comparison?tab=comparison")

    except Exception as e:
        comparison_result = f"❌ Error comparing files: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/download_result", methods=["POST"])
def download_result():
    global previous_data, previous_filename, merge_file2_data

    if not previous_data:
        return jsonify({"error": "No data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Comparison Report {date_str}.xlsx"

    try:
        # Create a temporary file
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            # Process data: Extract "No insurance" rows and remove from main sheets
            processed_data = {}
            no_ins_rows_list = []
            total_duplicate_patids_removed = 0
            duplicate_audit_frames = []
            local_system_date = request.form.get("local_system_date", "").strip()
            received_date_value = datetime.now().strftime("%m/%d/%Y")
            if local_system_date:
                try:
                    # Accept only MM/DD/YYYY to avoid accidental malformed values.
                    parsed_local_date = datetime.strptime(local_system_date, "%m/%d/%Y")
                    received_date_value = parsed_local_date.strftime("%m/%d/%Y")
                except ValueError:
                    # Keep server-date fallback when client value is invalid.
                    pass

            def _find_patient_id_column(df_src):
                for _col in df_src.columns:
                    col_norm = str(_col).strip().lower().replace("_", " ")
                    if (
                        col_norm in ["pat id", "patid", "patient id", "patientid"]
                        or ("pat" in col_norm and "id" in col_norm)
                        or ("patient" in col_norm and "id" in col_norm)
                    ):
                        return _col
                return None

            def _dedupe_by_patient_id(df_src, stage_name="", sheet_name=""):
                """Drop duplicate rows by normalized Patient ID (keep first)."""
                if df_src is None or df_src.empty:
                    return df_src, 0
                pat_col = _find_patient_id_column(df_src)
                if not pat_col:
                    return df_src, 0

                normalized_ids = df_src[pat_col].apply(normalize_patient_id)
                has_id = normalized_ids.notna() & (
                    normalized_ids.astype(str).str.strip() != ""
                )
                duplicate_mask = has_id & normalized_ids.duplicated(keep="first")
                removed_count = int(duplicate_mask.sum())
                if removed_count == 0:
                    return df_src, 0
                duplicate_rows = df_src[duplicate_mask].copy()
                if not duplicate_rows.empty:
                    duplicate_audit_frames.append(duplicate_rows)
                return df_src[~duplicate_mask].copy(), removed_count

            # Build a hard exclusion set from Conversion Report:
            # all patient IDs whose Status indicates Not Eligible.
            not_eligible_conversion_patids = set()
            conversion_patient_status_flags = {}
            eligible_conversion_insurance_map = {}
            eligible_conversion_secondary_map = {}
            eligible_conversion_status_map = {}
            if merge_file2_data:
                for _, conversion_df in merge_file2_data.items():
                    if conversion_df is None or conversion_df.empty:
                        continue

                    conversion_patient_col = None
                    conversion_status_col = None
                    conversion_primary_candidates = []
                    conversion_secondary_candidates = []
                    generic_primary_fallback_candidates = []
                    for col in conversion_df.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if conversion_patient_col is None and (
                            col_norm in ["pat id", "patid", "patient id", "patientid"]
                            or ("pat" in col_norm and "id" in col_norm)
                            or ("patient" in col_norm and "id" in col_norm)
                        ):
                            conversion_patient_col = col
                        if conversion_status_col is None and "status" in col_norm:
                            conversion_status_col = col
                        if "secondary" in col_norm and (
                            "ins" in col_norm or "insurance" in col_norm
                        ):
                            conversion_secondary_candidates.append(col)
                            continue
                        if "primary" in col_norm and (
                            "ins" in col_norm or "insurance" in col_norm
                        ):
                            conversion_primary_candidates.append(col)
                            continue
                        if col_norm in [
                            "insurance",
                            "insurance name",
                            "carrier",
                            "carrier name",
                        ]:
                            generic_primary_fallback_candidates.append(col)

                    if not conversion_primary_candidates:
                        conversion_primary_candidates = (
                            generic_primary_fallback_candidates
                        )

                    if not conversion_patient_col or not conversion_status_col:
                        continue

                    status_series = (
                        conversion_df[conversion_status_col]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                        .str.lower()
                        .str.replace(r"\s+", " ", regex=True)
                    )
                    not_eligible_mask = status_series.str.contains(
                        r"\bnot\s*eligible\b", regex=True, na=False
                    )
                    for idx, pat_val in conversion_df[conversion_patient_col].items():
                        normalized = normalize_patient_id(pat_val)
                        if not normalized:
                            continue
                        if normalized not in conversion_patient_status_flags:
                            conversion_patient_status_flags[normalized] = {
                                "has_not_eligible": False,
                                "has_other_status": False,
                            }
                        status_is_not_eligible = bool(not_eligible_mask.loc[idx])
                        if status_is_not_eligible:
                            conversion_patient_status_flags[normalized][
                                "has_not_eligible"
                            ] = True
                        else:
                            conversion_patient_status_flags[normalized][
                                "has_other_status"
                            ] = True

                    # Build exclusion set only for patients that are exclusively Not Eligible.
                    not_eligible_conversion_patids = {
                        pid
                        for pid, flags in conversion_patient_status_flags.items()
                        if flags.get("has_not_eligible") and not flags.get("has_other_status")
                    }

                    eligible_df = conversion_df[~not_eligible_mask].copy()
                    for _, conversion_row in eligible_df.iterrows():
                        normalized = normalize_patient_id(
                            conversion_row[conversion_patient_col]
                        )
                        if not normalized:
                            continue

                        selected_primary = ""
                        for primary_col in conversion_primary_candidates:
                            primary_val = conversion_row[primary_col]
                            if pd.notna(primary_val):
                                primary_str = str(primary_val).strip()
                                if primary_str:
                                    selected_primary = format_insurance_name(primary_str)
                                    break

                        selected_secondary = ""
                        for secondary_col in conversion_secondary_candidates:
                            secondary_val = conversion_row[secondary_col]
                            if pd.notna(secondary_val):
                                secondary_str = str(secondary_val).strip()
                                if secondary_str:
                                    selected_secondary = format_insurance_name(
                                        secondary_str
                                    )
                                    break

                        if selected_primary and normalized not in eligible_conversion_insurance_map:
                            eligible_conversion_insurance_map[normalized] = selected_primary
                        if selected_secondary and normalized not in eligible_conversion_secondary_map:
                            eligible_conversion_secondary_map[normalized] = selected_secondary

                        raw_status = conversion_row[conversion_status_col]
                        if pd.notna(raw_status) and normalized not in eligible_conversion_status_map:
                            eligible_conversion_status_map[normalized] = str(raw_status).strip()

            for sheet_name, df in previous_data.items():
                # Skip "NO INS" sheet if it already exists (to avoid processing it)
                if sheet_name == "NO INS":
                    continue

                df_clean = df.copy()
                # Always exclude terminated patients from final output.
                df_clean = _filter_not_eligible_rows(df_clean)

                # Enforce required default values in final output across all sheets.
                # 1) Received date / Recieve Date -> today's date
                # 2) Remark -> Workable
                # 3) Source -> conversion (only when blank)
                received_col = None
                for col in df_clean.columns:
                    col_norm = str(col).strip().lower().replace("_", " ")
                    if col_norm in {"received date", "recieve date"}:
                        received_col = col
                        break
                if received_col is None:
                    for col in df_clean.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if (
                            ("received" in col_norm and "date" in col_norm)
                            or ("recieve" in col_norm and "date" in col_norm)
                        ):
                            received_col = col
                            break
                if received_col is None:
                    received_col = "Received date"
                    df_clean[received_col] = ""
                df_clean[received_col] = received_date_value

                remark_col = None
                for col in df_clean.columns:
                    if str(col).strip().lower() == "remark":
                        remark_col = col
                        break
                if remark_col is None:
                    remark_col = "Remark"
                    df_clean[remark_col] = ""
                df_clean[remark_col] = "Workable"

                # Keep Source values as provided by compare step.
                # (Only conversion-appended rows are marked as "conversion" there.)
                source_col = None
                for col in df_clean.columns:
                    if str(col).strip().lower() == "source":
                        source_col = col
                        break
                if source_col is None:
                    source_col = "Source"
                    df_clean[source_col] = ""

                # Also hard-remove any PATID/Patient ID found as Not Eligible in Conversion Report.
                if not_eligible_conversion_patids:
                    output_patient_col = None
                    for col in df_clean.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if (
                            col_norm in ["pat id", "patid", "patient id", "patientid"]
                            or ("pat" in col_norm and "id" in col_norm)
                            or ("patient" in col_norm and "id" in col_norm)
                        ):
                            output_patient_col = col
                            break
                    if output_patient_col:
                        normalized_output_patids = df_clean[output_patient_col].apply(
                            normalize_patient_id
                        )
                        exclusion_mask = normalized_output_patids.isin(
                            not_eligible_conversion_patids
                        )
                        df_clean = df_clean[~exclusion_mask].copy()

                # De-duplicate by Patient ID before routing to Today / NO INS.
                df_clean, dup_removed = _dedupe_by_patient_id(
                    df_clean, stage_name="Sheet Processing", sheet_name=sheet_name
                )
                total_duplicate_patids_removed += dup_removed

                # Find "Dental Primary Ins Carr" column (case-insensitive, flexible matching)
                primary_ins_col = None
                for col in df_clean.columns:
                    col_lower = str(col).lower().strip()
                    # Match variations: "Dental Primary Ins Carr", "Dental Primary Insurance Carrier", etc.
                    if (
                        "dental" in col_lower
                        and "primary" in col_lower
                        and ("ins" in col_lower or "insurance" in col_lower)
                        and ("carr" in col_lower or "carrier" in col_lower)
                    ):
                        primary_ins_col = col
                        break

                # Fallback: if exact match not found, try simpler pattern
                if not primary_ins_col:
                    for col in df_clean.columns:
                        col_lower = str(col).lower().strip()
                        if (
                            "dental" in col_lower
                            and "primary" in col_lower
                            and ("ins" in col_lower or "insurance" in col_lower)
                        ):
                            primary_ins_col = col
                            break

                # Last resort: look for any column with "primary" and "insurance"
                if not primary_ins_col:
                    for col in df_clean.columns:
                        col_lower = str(col).lower().strip()
                        if "primary" in col_lower and (
                            "ins" in col_lower or "insurance" in col_lower
                        ):
                            primary_ins_col = col
                            break

                # Extract rows with "No insurance" in "Dental Primary Ins Carr"
                if primary_ins_col:

                    def is_no_insurance(val):
                        if pd.isna(val):
                            return False
                        val_str = str(val).strip()
                        # Case-insensitive matching for variations: "No insurance", "No Insurance", "NO INSURANCE", etc.
                        val_lower = val_str.lower()
                        # Check for exact matches or common variations
                        return (
                            val_lower == "no insurance"
                            or val_lower == "no ins"
                            or val_lower == "noinsurance"
                            or val_lower == "noins"
                            or val_lower.startswith("no insurance")
                            or val_lower.startswith("no ins")
                        )

                    no_ins_mask = df_clean[primary_ins_col].apply(is_no_insurance)
                    no_ins_df = df_clean[no_ins_mask].copy()

                    if len(no_ins_df) > 0:
                        no_ins_rows_list.append(no_ins_df)

                    # Remove "No insurance" rows from main sheet
                    df_clean = df_clean[~no_ins_mask].copy()

                processed_data[sheet_name] = df_clean

            # Create "NO INS" sheet from collected rows
            if no_ins_rows_list:
                no_ins_combined = pd.concat(no_ins_rows_list, ignore_index=True)
                if len(no_ins_combined) > 0:
                    no_ins_combined, dup_removed = _dedupe_by_patient_id(
                        no_ins_combined, stage_name="NO INS Combine", sheet_name="NO INS"
                    )
                    total_duplicate_patids_removed += dup_removed
                    processed_data["NO INS"] = no_ins_combined
                    # Build audit sheet: patients in NO INS who still have insurance in Conversion.
                    no_ins_patient_col = None
                    for col in no_ins_combined.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if (
                            col_norm in ["pat id", "patid", "patient id", "patientid"]
                            or ("pat" in col_norm and "id" in col_norm)
                            or ("patient" in col_norm and "id" in col_norm)
                        ):
                            no_ins_patient_col = col
                            break

                    if no_ins_patient_col:
                        audit_rows = []
                        seen_ids = set()
                        for _, no_ins_row in no_ins_combined.iterrows():
                            normalized = normalize_patient_id(no_ins_row[no_ins_patient_col])
                            if not normalized or normalized in seen_ids:
                                continue
                            conversion_primary = eligible_conversion_insurance_map.get(
                                normalized, ""
                            )
                            conversion_secondary = eligible_conversion_secondary_map.get(
                                normalized, ""
                            )
                            has_conversion_ins = bool(
                                str(conversion_primary).strip()
                                or str(conversion_secondary).strip()
                            )
                            if has_conversion_ins:
                                seen_ids.add(normalized)
                                audit_rows.append(
                                    {
                                        "Patient ID": normalized,
                                        "Conversion Primary Insurance": conversion_primary,
                                        "Conversion Secondary Insurance": conversion_secondary,
                                        "Conversion Status": eligible_conversion_status_map.get(
                                            normalized, ""
                                        ),
                                        "Issue": "In NO INS but insurance exists in Conversion",
                                    }
                                )

                        if audit_rows:
                            processed_data["INSURANCE_MISMATCH_AUDIT"] = pd.DataFrame(
                                audit_rows
                            )

            if duplicate_audit_frames:
                processed_data["DUPLICATE_AUDIT"] = pd.concat(
                    duplicate_audit_frames, ignore_index=True
                )
            else:
                audit_cols = []
                if processed_data:
                    first_df = next(iter(processed_data.values()))
                    if first_df is not None and hasattr(first_df, "columns"):
                        audit_cols = list(first_df.columns)
                if not audit_cols and previous_data:
                    first_prev_df = next(iter(previous_data.values()))
                    if first_prev_df is not None and hasattr(first_prev_df, "columns"):
                        audit_cols = list(first_prev_df.columns)
                processed_data["DUPLICATE_AUDIT"] = pd.DataFrame(
                    columns=audit_cols
                )

            # Write processed data to Excel
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                # Collect main sheets (not special sheets) to combine into "Today"
                main_sheets_data = []
                special_sheets = [
                    "NO INS",
                    "Zero ID",
                    "zero id",
                    "INSURANCE_MISMATCH_AUDIT",
                    "DUPLICATE_AUDIT",
                ]

                for sheet_name, df_clean in processed_data.items():
                    # Skip special sheets - they will be written separately
                    if sheet_name in special_sheets or sheet_name.lower() in [
                        s.lower() for s in special_sheets
                    ]:
                        continue

                    # Collect main sheet data
                    main_sheets_data.append((sheet_name, df_clean))

                # Write "Today" sheet (combine all main sheets)
                if main_sheets_data:
                    # Combine all main sheets into one
                    today_dataframes = []
                    for sheet_name, df_clean in main_sheets_data:
                        if not df_clean.empty:
                            today_dataframes.append(df_clean)

                    if today_dataframes:
                        today_df = pd.concat(today_dataframes, ignore_index=True)
                    else:
                        # If all main sheets are empty, create empty dataframe with columns from first sheet
                        today_df = (
                            main_sheets_data[0][1]
                            if main_sheets_data
                            else pd.DataFrame()
                        )

                    today_df, dup_removed = _dedupe_by_patient_id(
                        today_df, stage_name="Today Combine", sheet_name="Today"
                    )
                    total_duplicate_patids_removed += dup_removed

                    # Format "Appt Date" column to MM/DD/YYYY format
                    appt_date_col = None
                    for col in today_df.columns:
                        col_lower = (
                            col.lower().strip().replace(" ", "").replace("_", "")
                        )
                        if "appt" in col_lower and "date" in col_lower:
                            appt_date_col = col
                            break

                    if appt_date_col:

                        def format_date(date_val):
                            if pd.isna(date_val) or date_val == "":
                                return ""
                            try:
                                if isinstance(date_val, pd.Timestamp):
                                    date_obj = date_val
                                elif isinstance(date_val, str):
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(date_val)
                                else:
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(date_val)
                                return date_obj.strftime("%m/%d/%Y")
                            except (ValueError, TypeError, AttributeError):
                                return str(date_val)

                        today_df[appt_date_col] = today_df[appt_date_col].apply(
                            format_date
                        )
                        today_df[appt_date_col] = today_df[appt_date_col].astype(str)

                    today_df.to_excel(writer, sheet_name="Today", index=False)
                    _apply_imagen_excel_sheet_styling(writer, "Today", today_df)

                # Write special sheets (NO INS, Zero ID, etc.)
                for sheet_name, df_clean in processed_data.items():
                    if sheet_name not in special_sheets and sheet_name.lower() not in [
                        s.lower() for s in special_sheets
                    ]:
                        continue  # Already written as "Today"

                    # Format "Appt Date" column to MM/DD/YYYY format
                    appt_date_col = None
                    for col in df_clean.columns:
                        col_lower = (
                            col.lower().strip().replace(" ", "").replace("_", "")
                        )
                        if "appt" in col_lower and "date" in col_lower:
                            appt_date_col = col
                            break

                    if appt_date_col:

                        def format_date(date_val):
                            if pd.isna(date_val) or date_val == "":
                                return ""
                            try:
                                if isinstance(date_val, pd.Timestamp):
                                    date_obj = date_val
                                elif isinstance(date_val, str):
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(date_val)
                                else:
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(date_val)
                                return date_obj.strftime("%m/%d/%Y")
                            except (ValueError, TypeError, AttributeError):
                                return str(date_val)

                        df_clean[appt_date_col] = df_clean[appt_date_col].apply(
                            format_date
                        )
                        df_clean[appt_date_col] = df_clean[appt_date_col].astype(str)

                    df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df_clean)

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            # Clean up temporary file
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/upload_conversion", methods=["POST"])
def upload_conversion_file():
    global conversion_data, conversion_filename, conversion_result
    global airpay_step2_data, airpay_step3_data, airpay_step3_filename, airpay_step3_result
    global airpay_step4_data, airpay_step4_filename, airpay_step4_result

    from_airpay = request.form.get("from_airpay") == "1"
    saved_state = None
    if from_airpay:
        if not airpay_step2_data:
            airpay_step3_result = (
                "❌ Error: Complete Step 2 (Appointment Report) first."
            )
            return redirect("/comparison?tab=airpay")
        saved_state = (conversion_data, conversion_filename, conversion_result)

    def _finish_conversion_upload():
        global conversion_data, conversion_filename, conversion_result
        global airpay_step3_data, airpay_step3_filename, airpay_step3_result
        global airpay_step4_data, airpay_step4_filename, airpay_step4_result
        if from_airpay:
            ok = (
                conversion_data is not None
                and conversion_result
                and "error" not in str(conversion_result).lower()
                and "processing completed successfully"
                in str(conversion_result).lower()
            )
            if ok:
                airpay_rename = {
                    "appt date": "Appointment Date",
                    "pat id": "(PMS) Patient ID",
                    "status": "Remark",
                }
                airpay_step3_data = {}
                for sheet_name, sheet_df in conversion_data.items():
                    df_out = sheet_df.copy(deep=True)
                    rename_map = {}
                    for col in df_out.columns:
                        key = str(col).strip().lower()
                        if key in airpay_rename:
                            rename_map[col] = airpay_rename[key]
                    if rename_map:
                        df_out = df_out.rename(columns=rename_map)
                    df_out = _airpay_step2_add_payer_columns(df_out)
                    airpay_step3_data[sheet_name] = df_out
                airpay_step3_filename = conversion_filename
                airpay_step3_result = conversion_result
                airpay_step4_data = None
                airpay_step4_filename = None
                airpay_step4_result = None
            else:
                airpay_step3_result = (
                    conversion_result or "❌ Error processing Conversion Report"
                )
            if saved_state is not None:
                conversion_data, conversion_filename, conversion_result = saved_state
            return redirect("/comparison?tab=airpay")
        return redirect("/comparison?tab=conversion")

    if "file" not in request.files:
        conversion_result = "❌ Error: No file provided"
        return _finish_conversion_upload()

    file = request.files["file"]
    if file.filename == "":
        conversion_result = "❌ Error: No file selected"
        return _finish_conversion_upload()

    try:
        # Get filename without saving to disk
        filename = secure_filename(file.filename)

        # Read Excel file directly from memory WITHOUT headers (we'll find header row)
        file.seek(0)  # Reset file pointer to beginning
        conversion_data = pd.read_excel(
            file, sheet_name=None, engine="openpyxl", header=None
        )
        conversion_filename = filename

        # Step 1: Find header row, set it as column names, then remove blank rows
        cleaned_data = {}
        for sheet_name, df in conversion_data.items():
            # Convert all column names to strings (they'll be 0, 1, 2, etc. since header=None)
            df.columns = [str(i) for i in range(len(df.columns))]

            # Find the header row by looking for "Insurance Note" column
            header_row_index = None
            for idx in range(min(10, len(df))):
                row_values = []
                for col_idx in df.columns:
                    val = df.iloc[idx][col_idx]
                    row_values.append(str(val).lower().strip() if pd.notna(val) else "")

                # Check if this row contains "insurance note"
                if "insurance note" in row_values:
                    header_row_index = idx
                    break

            if header_row_index is not None:
                # Set the header row as column names
                new_columns = []
                for col_idx in df.columns:
                    val = df.iloc[header_row_index][col_idx]
                    col_name = (
                        str(val).strip()
                        if pd.notna(val) and str(val).strip() != ""
                        else f"Unnamed_{col_idx}"
                    )
                    new_columns.append(col_name)
                df.columns = new_columns

                # Remove all rows up to and including the header row
                df = df.iloc[header_row_index + 1 :].reset_index(drop=True)

                # Find Pat ID column
                pat_id_col = None
                for col in df.columns:
                    if col.lower().strip().replace(" ", "").replace("_", "") == "patid":
                        pat_id_col = col
                        break

                # Only remove blank rows at the beginning (rows with no Patient ID)
                rows_to_remove_from_start = 0
                if pat_id_col:
                    for i in range(min(4, len(df))):
                        pat_id = df.iloc[i][pat_id_col]
                        pat_id_str = str(pat_id).strip() if pd.notna(pat_id) else ""

                        # If this row has no Patient ID, mark it for removal
                        if not pat_id_str or pat_id_str == "nan":
                            rows_to_remove_from_start += 1
                        else:
                            # Stop when we hit the first row with a Patient ID
                            break

                if rows_to_remove_from_start > 0:
                    df = df.iloc[rows_to_remove_from_start:].reset_index(drop=True)

                # Remove blank rows from the bottom (rows with no Patient ID)
                rows_to_remove_from_end = 0
                if pat_id_col:
                    start_idx = max(0, len(df) - 9)
                    for i in range(start_idx, len(df)):
                        pat_id = df.iloc[i][pat_id_col]
                        pat_id_str = str(pat_id).strip() if pd.notna(pat_id) else ""

                        # If this row has no Patient ID, it's blank and should be removed
                        if not pat_id_str or pat_id_str == "nan":
                            rows_to_remove_from_end += 1

                if rows_to_remove_from_end > 0:
                    df = df.iloc[:-rows_to_remove_from_end].reset_index(drop=True)

            cleaned_data[sheet_name] = df

        conversion_data = cleaned_data

        # Step 2: Remove "Unnamed_<random_number>" columns from all sheets
        cleaned_data = {}
        for sheet_name, df in conversion_data.items():
            # Convert column names to strings first, then remove columns that match "Unnamed_<number>" pattern
            df.columns = df.columns.astype(str)
            # Remove columns that match "Unnamed_" followed by digits
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed_\\d+$", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
        conversion_data = cleaned_data

        # Step 3: Validate "Insurance Note" column exists in all sheets
        missing_sheets = []
        for sheet_name, df in conversion_data.items():
            columns = [col.lower().strip() for col in df.columns]
            if "insurance note" not in columns:
                missing_sheets.append(sheet_name)

        if missing_sheets:
            conversion_result = f"❌ Validation Error: 'Insurance Note' column not found in the following sheets: {', '.join(missing_sheets)}\n\nAvailable columns in first sheet: {list(conversion_data[list(conversion_data.keys())[0]].columns) if conversion_data else 'N/A'}"
            conversion_data = None
            conversion_filename = None
        else:
            # Step 4: Process the Insurance Note column
            processed_sheets = {}
            total_rows_processed = 0
            patient_name_created = False
            total_duplicates_removed = 0

            for sheet_name, df in conversion_data.items():
                # Find Insurance Note column (case-insensitive)
                insurance_note_col = None
                for col in df.columns:
                    if col.lower().strip() == "insurance note":
                        insurance_note_col = col
                        break

                if insurance_note_col:
                    # Create a copy of the dataframe
                    processed_df = df.copy()

                    # Remove "Conversion" column if it exists (we don't want this column)
                    if "Conversion" in processed_df.columns:
                        processed_df = processed_df.drop(columns=["Conversion"])

                    # Extract insurance names and format them
                    def extract_and_format_insurance(note_text):
                        """Extract insurance name from Insurance Note text and format it"""
                        if pd.isna(note_text) or note_text == "":
                            return ""

                        note_str = str(note_text).strip()
                        import re

                        # Pattern: "From Conversion Carrier: <insurance_name> | ..." or "from conversion carrier: <insurance_name>|..."
                        # Use regex to find "From Conversion Carrier:" (case-insensitive) and extract everything after it until "|" or end of string
                        pattern = (
                            r"from\s+conversion\s+carrier\s*:\s*([^|]+?)(?:\s*\||$)"
                        )
                        match = re.search(pattern, note_str, re.IGNORECASE)

                        if match:
                            insurance_name = match.group(1).strip()
                            # Format the insurance name using existing function
                            return format_insurance_name(insurance_name)

                        # If pattern doesn't match, try to format the whole text
                        return format_insurance_name(note_str)

                    # Extract status from Insurance Note
                    def extract_status(note_text):
                        """Extract status from Insurance Note text - captures only the status value and discards all text after it.
                        Handles multi-word statuses (e.g., "Not Eligible") and stops at the first "-" character after the status.
                        Returns 'Conversion' if no status value is found."""
                        if pd.isna(note_text) or note_text == "":
                            return "Conversion"

                        note_str = str(note_text).strip()

                        # Pattern: "Status - <status>" - capture the status value, stop at first "-" after status or other delimiters
                        # Look for "Status -" or "Status-" followed by the status value
                        # Status value can be multiple words (e.g., "Not Eligible", "Eligible")
                        # Stop at the first "-" character after the status, or at ], |, comma, or end of string
                        import re

                        # Match "Status -" or "Status-" followed by the status value
                        # Capture everything (including spaces for multi-word statuses) until we hit:
                        # - A "-" character (not the one after "Status")
                        # - A "]" bracket
                        # - A "|" pipe
                        # - A comma
                        # - End of string
                        # Use non-greedy matching to stop at the first delimiter
                        status_pattern = r"Status\s*-\s*([^-]+?)(?:\s*-|]|\||,|$)"
                        match = re.search(status_pattern, note_str, re.IGNORECASE)
                        if match:
                            status = match.group(1).strip()
                            # Remove any trailing whitespace or delimiters
                            status = status.rstrip(" ]|,")
                            return status

                        # If no status found, return 'Conversion' instead of empty string
                        return "Conversion"

                    # Apply extraction and formatting
                    processed_df["Formatted Insurance"] = processed_df[
                        insurance_note_col
                    ].apply(extract_and_format_insurance)
                    processed_df["Status"] = processed_df[insurance_note_col].apply(
                        extract_status
                    )

                    # Update Status based on Eligibility column
                    # Find Eligibility column (case-insensitive, flexible matching)
                    eligibility_col = None
                    for col in processed_df.columns:
                        col_lower = (
                            col.lower().strip().replace(" ", "").replace("_", "")
                        )
                        if "eligibility" in col_lower:
                            eligibility_col = col
                            break

                    if eligibility_col:
                        # Apply logic: ✗ -> Workable, ✓ -> Completed
                        def set_status_from_eligibility(row):
                            eligibility_val = row[eligibility_col]
                            if pd.notna(eligibility_val):
                                eligibility_str = str(eligibility_val).strip()
                                if (
                                    "✗" in eligibility_str
                                    or "x" in eligibility_str.lower()
                                ):
                                    return "Workable"
                                elif (
                                    "✓" in eligibility_str
                                    or "√" in eligibility_str
                                    or "check" in eligibility_str.lower()
                                ):
                                    return "Completed"
                            # If no eligibility match, keep existing status
                            return row["Status"]

                        processed_df["Status"] = processed_df.apply(
                            set_status_from_eligibility, axis=1
                        )

                    # Create "Patient Name" column from "Patient Last Name" and "Patient First Name"
                    def find_column(columns, target_names):
                        """Find column matching any of the target names (case-insensitive, flexible matching)"""
                        for col in columns:
                            col_lower = (
                                col.lower().strip().replace(" ", "").replace("_", "")
                            )
                            for target in target_names:
                                target_lower = (
                                    target.lower()
                                    .strip()
                                    .replace(" ", "")
                                    .replace("_", "")
                                )
                                if col_lower == target_lower:
                                    return col
                        # Try partial matching as fallback
                        for col in columns:
                            col_lower = col.lower().strip()
                            for target in target_names:
                                target_lower = target.lower().strip()
                                if (
                                    target_lower in col_lower
                                    or col_lower in target_lower
                                ):
                                    return col
                        return None

                    patient_last_name_col = find_column(
                        processed_df.columns,
                        [
                            "Patient Last Name",
                            "PatientLastName",
                            "patient last name",
                            "Last Name",
                            "LastName",
                        ],
                    )
                    patient_first_name_col = find_column(
                        processed_df.columns,
                        [
                            "Patient First Name",
                            "PatientFirstName",
                            "patient first name",
                            "First Name",
                            "FirstName",
                        ],
                    )

                    if patient_last_name_col and patient_first_name_col:
                        # Create Patient Name column with format "<last_name>, <first_name>"
                        def combine_names(row):
                            last_name = (
                                str(row[patient_last_name_col]).strip()
                                if pd.notna(row[patient_last_name_col])
                                else ""
                            )
                            first_name = (
                                str(row[patient_first_name_col]).strip()
                                if pd.notna(row[patient_first_name_col])
                                else ""
                            )

                            # Format as "<last_name>, <first_name>"
                            if last_name and first_name:
                                return f"{last_name}, {first_name}"
                            elif last_name:
                                return last_name
                            elif first_name:
                                return first_name
                            else:
                                return ""

                        # Create the Patient Name column
                        processed_df["Patient Name"] = processed_df.apply(
                            combine_names, axis=1
                        )
                        patient_name_created = True

                        # Remove Patient Last Name and Patient First Name columns
                        processed_df = processed_df.drop(
                            columns=[patient_last_name_col, patient_first_name_col]
                        )

                    # Find position of Insurance Note column and insert new columns after it
                    insurance_note_index = processed_df.columns.get_loc(
                        insurance_note_col
                    )
                    # Move the new columns to right after Insurance Note
                    cols = list(processed_df.columns)
                    # Remove new columns from their current position (if they exist)
                    cols_to_remove = ["Formatted Insurance", "Status"]
                    if "Patient Name" in cols:
                        cols_to_remove.append("Patient Name")
                    for col_name in cols_to_remove:
                        if col_name in cols:
                            cols.remove(col_name)
                    # Insert new columns after Insurance Note
                    cols.insert(insurance_note_index + 1, "Formatted Insurance")
                    cols.insert(insurance_note_index + 2, "Status")
                    # Insert Patient Name column if it was created (after Status)
                    if "Patient Name" in processed_df.columns:
                        status_index = cols.index("Status")
                        cols.insert(status_index + 1, "Patient Name")

                    # Ensure Patient Name is in cols if it was created
                    if patient_name_created:
                        if "Patient Name" not in cols:
                            # Add it after Status
                            if "Status" in cols:
                                status_index = cols.index("Status")
                                cols.insert(status_index + 1, "Patient Name")
                            else:
                                # If Status not found, add at end
                                cols.append("Patient Name")

                    # Reorder dataframe with all columns
                    processed_df = processed_df[cols]

                    # Rename "Formatted Insurance" to "Dental Primary Ins Carr" and create "Dental Secondary Ins Carr"
                    if "Formatted Insurance" in processed_df.columns:
                        # Find Pat ID column (flexible matching)
                        pat_id_col = None
                        pat_id_variations = [
                            "Pat ID",
                            "PATID",
                            "PatID",
                            "pat id",
                            "Patient ID",
                            "PatientID",
                            "patient id",
                        ]
                        for col in processed_df.columns:
                            col_lower = (
                                col.lower().strip().replace(" ", "").replace("_", "")
                            )
                            for variation in pat_id_variations:
                                if col_lower == variation.lower().strip().replace(
                                    " ", ""
                                ).replace("_", ""):
                                    pat_id_col = col
                                    break
                            if pat_id_col:
                                break

                        if pat_id_col:
                            # Count rows before consolidation
                            rows_before = len(processed_df)

                            # Group by Pat ID and consolidate insurance information
                            def consolidate_by_pat_id(group):
                                # Get unique insurance names for this Pat ID (preserve order of first occurrence)
                                insurance_names = []
                                seen = set()
                                for ins in group["Formatted Insurance"]:
                                    if pd.notna(ins):
                                        ins_str = str(ins).strip()
                                        if ins_str and ins_str not in seen:
                                            insurance_names.append(ins_str)
                                            seen.add(ins_str)

                                # Take the first row as base
                                first_row = group.iloc[0].copy()

                                # Set Primary Insurance (first unique insurance)
                                if len(insurance_names) > 0:
                                    first_row["Dental Primary Ins Carr"] = (
                                        insurance_names[0]
                                    )
                                else:
                                    first_row["Dental Primary Ins Carr"] = ""

                                # Set Secondary Insurance (second unique insurance if exists)
                                if len(insurance_names) > 1:
                                    first_row["Dental Secondary Ins Carr"] = (
                                        insurance_names[1]
                                    )
                                else:
                                    first_row["Dental Secondary Ins Carr"] = ""

                                return first_row.to_dict()

                            # DO NOT consolidate by Pat ID - keep all rows including duplicates
                            # Instead, just update each row's insurance columns from the Formatted Insurance
                            rows_before = len(processed_df)

                            # Apply insurance values to each row without consolidating
                            for idx, row in processed_df.iterrows():
                                pat_id = row[pat_id_col]
                                # Find all rows with this Pat ID to get unique insurance values
                                same_id_rows = processed_df[
                                    processed_df[pat_id_col] == pat_id
                                ]

                                # Get insurance names for this Pat ID (preserve row order)
                                # Keep full ordered list to support case where first and second are the same.
                                ordered_insurance_names = []
                                for ins in same_id_rows["Formatted Insurance"]:
                                    if pd.notna(ins):
                                        ins_str = str(ins).strip()
                                        if ins_str:
                                            ordered_insurance_names.append(ins_str)

                                # Also keep unique list for fallback behavior.
                                insurance_names = []
                                seen = set()
                                for ins_str in ordered_insurance_names:
                                    if ins_str not in seen:
                                        insurance_names.append(ins_str)
                                        seen.add(ins_str)

                                # Set Primary Insurance (first unique insurance)
                                if len(insurance_names) > 0:
                                    processed_df.at[idx, "Dental Primary Ins Carr"] = (
                                        insurance_names[0]
                                    )
                                else:
                                    processed_df.at[idx, "Dental Primary Ins Carr"] = ""

                                # Set Secondary Insurance:
                                # 1) Use second encountered insurance when available (even if same as first)
                                # 2) Else fallback to second unique insurance if available
                                # 3) Else blank
                                secondary_value = ""
                                if len(ordered_insurance_names) > 1:
                                    secondary_value = ordered_insurance_names[1]
                                elif len(insurance_names) > 1:
                                    secondary_value = insurance_names[1]
                                processed_df.at[idx, "Dental Secondary Ins Carr"] = (
                                    secondary_value
                                )

                            # Track stats (no rows consolidated since we keep duplicates)
                            rows_after = len(processed_df)
                            rows_consolidated = 0  # No consolidation
                            total_duplicates_removed += rows_consolidated

                            # Remove the old "Formatted Insurance" column
                            if "Formatted Insurance" in processed_df.columns:
                                processed_df = processed_df.drop(
                                    columns=["Formatted Insurance"]
                                )

                            # Ensure "Dental Primary Ins Carr" and "Dental Secondary Ins Carr" columns exist
                            if "Dental Primary Ins Carr" not in processed_df.columns:
                                processed_df["Dental Primary Ins Carr"] = ""
                            if "Dental Secondary Ins Carr" not in processed_df.columns:
                                processed_df["Dental Secondary Ins Carr"] = ""

                            # Reorder columns to place insurance columns after Pat ID
                            cols_list = list(processed_df.columns)
                            # Remove insurance columns from their current position
                            for col_name in [
                                "Dental Primary Ins Carr",
                                "Dental Secondary Ins Carr",
                            ]:
                                if col_name in cols_list:
                                    cols_list.remove(col_name)

                            # Find Pat ID column position
                            if pat_id_col in cols_list:
                                pat_id_index = cols_list.index(pat_id_col)
                                # Insert insurance columns after Pat ID
                                cols_list.insert(
                                    pat_id_index + 1, "Dental Primary Ins Carr"
                                )
                                cols_list.insert(
                                    pat_id_index + 2, "Dental Secondary Ins Carr"
                                )
                            else:
                                # If Pat ID not found, add at the end
                                cols_list.append("Dental Primary Ins Carr")
                                cols_list.append("Dental Secondary Ins Carr")

                            # Ensure Status column is preserved in the column list
                            if (
                                "Status" in processed_df.columns
                                and "Status" not in cols_list
                            ):
                                cols_list.append("Status")

                            processed_df = processed_df[cols_list]

                            # Count rows after consolidation
                            rows_after = len(processed_df)
                            rows_consolidated = rows_before - rows_after
                            total_duplicates_removed += rows_consolidated
                        else:
                            # If Pat ID column not found, just rename the column
                            processed_df = processed_df.rename(
                                columns={
                                    "Formatted Insurance": "Dental Primary Ins Carr"
                                }
                            )
                            processed_df["Dental Secondary Ins Carr"] = ""
                            # Ensure Status column exists
                            if "Status" not in processed_df.columns:
                                processed_df["Status"] = "Conversion"
                    else:
                        # If Formatted Insurance column doesn't exist, create empty insurance columns
                        processed_df["Dental Primary Ins Carr"] = ""
                        processed_df["Dental Secondary Ins Carr"] = ""
                        # Ensure Status column exists
                        if "Status" not in processed_df.columns:
                            processed_df["Status"] = "Conversion"

                    processed_sheets[sheet_name] = processed_df
                    total_rows_processed += len(processed_df)

                    # Debug: Print columns to verify Status is included
                    print(
                        f"DEBUG - Sheet '{sheet_name}' columns: {list(processed_df.columns)}"
                    )
                    if "Status" in processed_df.columns:
                        print(
                            f"DEBUG - Status column exists with values: {processed_df['Status'].unique()[:5]}"
                        )
                    else:
                        print("DEBUG - WARNING: Status column NOT FOUND!")
                else:
                    processed_sheets[sheet_name] = df

            # Update conversion_data with processed data
            conversion_data = processed_sheets

            # Remove "Time" and "MI" columns from all sheets
            cleaned_data = {}
            columns_removed_count = {}
            for sheet_name, df in conversion_data.items():
                df_cleaned = df.copy()
                removed_cols = []

                # Remove "Time" column (case-insensitive)
                for col in df_cleaned.columns:
                    if str(col).strip().lower() == "time":
                        df_cleaned = df_cleaned.drop(columns=[col])
                        removed_cols.append(col)
                        break

                # Remove "MI" column (case-insensitive)
                for col in df_cleaned.columns:
                    if str(col).strip().lower() == "mi":
                        df_cleaned = df_cleaned.drop(columns=[col])
                        removed_cols.append(col)
                        break

                cleaned_data[sheet_name] = df_cleaned
                if removed_cols:
                    columns_removed_count[sheet_name] = removed_cols

            conversion_data = cleaned_data

            # Arrange columns in specified order
            column_order = [
                "Office Name",
                "Appt Date",
                "Pat ID",
                "Patient Name",
                "Dental Primary Ins Carr",
                "Dental Secondary Ins Carr",
                "Group No",
                "Insurance Note",
                "Status",
            ]

            ordered_data = {}
            for sheet_name, df in conversion_data.items():
                df_ordered = df.copy()

                # Find actual column names (case-insensitive matching)
                ordered_cols = []
                remaining_cols = list(df_ordered.columns)

                for target_col in column_order:
                    found = False
                    for col in remaining_cols:
                        if str(col).strip().lower() == target_col.lower():
                            ordered_cols.append(col)
                            remaining_cols.remove(col)
                            found = True
                            break
                    if not found:
                        # Try partial matching for flexible column names
                        for col in remaining_cols:
                            col_lower = str(col).lower().strip()
                            target_lower = target_col.lower().strip()
                            if target_lower in col_lower or col_lower in target_lower:
                                ordered_cols.append(col)
                                remaining_cols.remove(col)
                                found = True
                                break

                # Add remaining columns that weren't in the specified order
                ordered_cols.extend(remaining_cols)

                # Reorder dataframe columns
                df_ordered = df_ordered[ordered_cols]
                ordered_data[sheet_name] = df_ordered

            conversion_data = ordered_data

            # Build columns added message
            columns_added_msg = "- 'Dental Primary Ins Carr' - Extracted and formatted insurance names (first insurance for each Pat ID)\n- 'Dental Secondary Ins Carr' - Second insurance for Pat IDs with multiple insurances\n- 'Status' - Extracted status values (shows 'Conversion' when no status is found)"
            if patient_name_created:
                columns_added_msg += "\n- 'Patient Name' - Created from 'Patient Last Name' and 'Patient First Name' (format: <last_name>, <first_name>)"

            # Build consolidation message
            dedup_msg = ""
            if total_duplicates_removed > 0:
                dedup_msg = f"\n\n🔄 Row Consolidation:\n- Consolidated {total_duplicates_removed} row(s) with same Pat ID\n- Multiple insurances for same Pat ID: first in 'Dental Primary Ins Carr', second in 'Dental Secondary Ins Carr'"

            conversion_result = f"✅ Validation and processing completed successfully!\n\n📊 File loaded: {filename}\n📋 Sheets processed: {len(conversion_data)}\n📋 Sheet names: {', '.join(list(conversion_data.keys()))}\n📊 Total rows processed: {total_rows_processed}{dedup_msg}\n\n✅ New columns added:\n{columns_added_msg}\n💾 Ready to download the processed file!"

        return _finish_conversion_upload()

    except Exception as e:
        conversion_result = f"❌ Error uploading Conversion Report: {str(e)}"
        conversion_data = None
        conversion_filename = None
        return _finish_conversion_upload()


@app.route("/download_conversion", methods=["POST"])
def download_conversion_result():
    global conversion_data, conversion_filename

    if not conversion_data:
        return jsonify({"error": "No data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Conversion Report {date_str}.xlsx"

    try:
        # Create a temporary file
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in conversion_data.items():
                    # Remove "Conversion" column if it exists (safety check)
                    df_clean = df.copy()
                    if "Conversion" in df_clean.columns:
                        df_clean = df_clean.drop(columns=["Conversion"])

                    # Format "Appt Date" column to MM/DD/YYYY format
                    appt_date_col = None
                    for col in df_clean.columns:
                        if col.lower().strip() == "appt date":
                            appt_date_col = col
                            break

                    if appt_date_col:
                        # Convert dates to MM/DD/YYYY format
                        def format_date(date_val):
                            if pd.isna(date_val) or date_val == "":
                                return ""
                            try:
                                # Convert to datetime if not already
                                if isinstance(date_val, pd.Timestamp):
                                    date_obj = date_val
                                elif isinstance(date_val, str):
                                    # Try to parse string date
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(
                                            date_val
                                        )  # Return original if can't parse
                                else:
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(
                                            date_val
                                        )  # Return original if can't parse

                                # Format as MM/DD/YYYY
                                return date_obj.strftime("%m/%d/%Y")
                            except (ValueError, TypeError, AttributeError):
                                # If parsing fails, return as-is
                                return str(date_val)

                        df_clean[appt_date_col] = df_clean[appt_date_col].apply(
                            format_date
                        )

                    df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df_clean)

            # Clear data after successful download
            global conversion_result
            conversion_data = None
            conversion_filename = None
            conversion_result = None

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            # Clean up temporary file
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_comparison", methods=["POST"])
def reset_comparison():
    global raw_data, previous_data, raw_filename, previous_filename, comparison_result
    global merge_file1_data, merge_file2_data, merge_file1_filename, merge_file2_filename, merge_result
    # Explicitly do NOT touch conversion_data, conversion_filename, or conversion_result

    try:
        # Reset ONLY comparison tool variables - do not affect conversion tool
        raw_data = None
        previous_data = None
        raw_filename = None
        previous_filename = None
        comparison_result = None
        merge_file1_data = None
        merge_file2_data = None
        merge_file1_filename = None
        merge_file2_filename = None
        merge_result = "🔄 Comparison tool reset successfully! All files and data have been cleared."

        return redirect("/comparison?tab=comparison")

    except Exception as e:
        comparison_result = f"❌ Error resetting comparison tool: {str(e)}"
        return redirect("/comparison?tab=comparison")


@app.route("/reset_conversion", methods=["POST"])
def reset_conversion():
    global conversion_data, conversion_filename, conversion_result
    # Explicitly do NOT touch raw_data, previous_data, raw_filename, previous_filename, or comparison_result

    try:
        # Reset ONLY conversion tool variables - do not affect comparison tool
        conversion_data = {}
        conversion_filename = None
        conversion_result = "🔄 Conversion tool reset successfully! All files and data have been cleared."

        return redirect("/comparison?tab=conversion")

    except Exception as e:
        conversion_result = f"❌ Error resetting conversion tool: {str(e)}"
        return redirect("/comparison?tab=conversion")


def reformat_insurance_column(df, source_column, new_column_name):
    """Reformat the source column and create a new column next to it"""
    if source_column not in df.columns:
        return None, f"Column '{source_column}' not found in sheet."

    # Apply the reformatting
    df[new_column_name] = df[source_column].apply(format_insurance_name)

    # Get the position of the source column
    source_col_idx = df.columns.get_loc(source_column)

    # Reorder columns to place new column right after source column
    cols = df.columns.tolist()
    # Remove new column from its current position
    cols.remove(new_column_name)
    # Insert it right after source column
    cols.insert(source_col_idx + 1, new_column_name)
    df = df[cols]

    return df, None


def process_insurance_formatting(
    data_dict,
    source_column="Dental Primary Ins Carr",
    new_column_name="formated insurance names",
):
    """Process all sheets in the Excel file for insurance formatting"""
    output_lines = []
    output_lines.append("=" * 70)
    output_lines.append("PROCESSING EXCEL FILE - REFORMATTING COLUMNS")
    output_lines.append("=" * 70)
    output_lines.append("")

    processed_sheets = {}

    for sheet_name, df in data_dict.items():
        output_lines.append(f"📋 Processing sheet: {sheet_name}")
        output_lines.append(
            f"   Original shape: {df.shape[0]} rows × {df.shape[1]} columns"
        )

        if source_column not in df.columns:
            output_lines.append(
                f"   ⚠️  Column '{source_column}' not found. Skipping this sheet."
            )
            processed_sheets[sheet_name] = df
            output_lines.append("")
            continue

        # Reformat the column
        df_processed, error = reformat_insurance_column(
            df.copy(), source_column, new_column_name
        )

        if error:
            output_lines.append(f"   ❌ Error: {error}")
            processed_sheets[sheet_name] = df
        else:
            processed_sheets[sheet_name] = df_processed
            output_lines.append(f"   ✅ Column reformatted successfully!")
            output_lines.append(
                f"   New shape: {df_processed.shape[0]} rows × {df_processed.shape[1]} columns"
            )

            # Show sample
            sample_df = df_processed[[source_column, new_column_name]].head(10)
            output_lines.append(f"   Sample of original vs formatted (first 10 rows):")
            output_lines.append(sample_df.to_string(index=False))
            output_lines.append(
                f"   Total formatted entries: {df_processed[new_column_name].notna().sum()}"
            )
            output_lines.append(
                f"   Unique formatted values: {df_processed[new_column_name].value_counts().head(10).to_string()}"
            )

        output_lines.append("")

    output_lines.append("=" * 70)
    output_lines.append("PROCESSING COMPLETE!")
    output_lines.append("=" * 70)

    return processed_sheets, "\n".join(output_lines)


@app.route("/upload_insurance_formatting", methods=["POST"])
def upload_insurance_formatting():
    global insurance_formatting_data, insurance_formatting_filename, insurance_formatting_result, insurance_formatting_output

    if "file" not in request.files:
        insurance_formatting_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=insurance")

    file = request.files["file"]
    if file.filename == "":
        insurance_formatting_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=insurance")

    try:
        # Get filename without saving to disk
        filename = secure_filename(file.filename)

        # Read Excel file directly from memory (no disk storage)
        file.seek(0)  # Reset file pointer to beginning
        excel_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets
        cleaned_data = {}
        for sheet_name, df in excel_data.items():
            # Convert column names to strings first, then remove columns that start with "Unnamed:"
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned

        # Process all sheets automatically
        insurance_formatting_data, insurance_formatting_output = (
            process_insurance_formatting(cleaned_data)
        )
        insurance_formatting_filename = filename

        # Count sheets processed
        sheets_count = len(insurance_formatting_data)
        insurance_formatting_result = f"✅ Processing complete! Processed {sheets_count} sheet(s). Formatted insurance names column added to all sheets."

        return redirect("/comparison?tab=insurance")

    except Exception as e:
        insurance_formatting_result = f"❌ Error processing file: {str(e)}"
        insurance_formatting_output = f"Error: {str(e)}"
        return redirect("/comparison?tab=insurance")


@app.route("/download_insurance_formatting", methods=["POST"])
def download_insurance_formatting():
    global insurance_formatting_data, insurance_formatting_filename, insurance_formatting_result, insurance_formatting_output

    if not insurance_formatting_data:
        return jsonify({"error": "No data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Formatted Insurance {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        # Create a temporary file
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in insurance_formatting_data.items():
                    df_clean = df.copy()

                    # Format "Appointment Date" column to MM/DD/YYYY format (flexible column name search)
                    appt_date_col = None
                    for col in df_clean.columns:
                        col_lower = (
                            col.lower().strip().replace(" ", "").replace("_", "")
                        )
                        # Check for variations: "appointment date", "appt date", "apptdate", etc.
                        if (
                            "appointment" in col_lower or "appt" in col_lower
                        ) and "date" in col_lower:
                            appt_date_col = col
                            break

                    if appt_date_col:
                        # Convert dates to MM/DD/YYYY format
                        def format_date(date_val):
                            if pd.isna(date_val) or date_val == "":
                                return ""
                            try:
                                # Convert to datetime if not already
                                if isinstance(date_val, pd.Timestamp):
                                    date_obj = date_val
                                elif isinstance(date_val, str):
                                    # Try to parse string date
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(
                                            date_val
                                        )  # Return original if can't parse
                                else:
                                    date_obj = pd.to_datetime(date_val, errors="coerce")
                                    if pd.isna(date_obj):
                                        return str(
                                            date_val
                                        )  # Return original if can't parse

                                # Format as MM/DD/YYYY
                                return date_obj.strftime("%m/%d/%Y")
                            except (ValueError, TypeError, AttributeError):
                                # If parsing fails, return as-is
                                return str(date_val)

                        # Format dates and convert column to string type to prevent Excel auto-formatting
                        df_clean[appt_date_col] = df_clean[appt_date_col].apply(
                            format_date
                        )
                        df_clean[appt_date_col] = df_clean[appt_date_col].astype(str)

                    df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df_clean)

            # Clear data after successful download
            insurance_formatting_data = None
            insurance_formatting_filename = None
            insurance_formatting_result = None
            insurance_formatting_output = ""

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            # Clean up temporary file
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_insurance_formatting", methods=["POST"])
def reset_insurance_formatting():
    global insurance_formatting_data, insurance_formatting_filename, insurance_formatting_result, insurance_formatting_output
    # Explicitly do NOT touch other tool variables

    try:
        # Reset ONLY insurance formatting tool variables
        insurance_formatting_data = {}
        insurance_formatting_filename = None
        insurance_formatting_result = "🔄 Insurance formatting tool reset successfully! All files and data have been cleared."
        insurance_formatting_output = ""

        return redirect("/comparison?tab=insurance")

    except Exception as e:
        insurance_formatting_result = (
            f"❌ Error resetting insurance formatting tool: {str(e)}"
        )
        return redirect("/comparison?tab=insurance")


# Remarks update functions (from excel-remark)
def process_remarks_excel_file(file_stream):
    """Process uploaded Excel file and extract Patient ID, Remark, and Agent Name data.
    Checks all sheets to find the one with required columns."""
    try:
        from openpyxl import load_workbook

        wb = load_workbook(file_stream)
        ws = None
        patient_id_col = None
        remark_col = None
        agent_name_col = None
        header_row = 1
        selected_sheet_name = None  # Track which sheet was selected

        # Check if "Today" sheet exists
        if "Today" not in wb.sheetnames:
            available_sheets = ", ".join(wb.sheetnames)
            raise Exception(
                f'Sheet "Today" not found in Excel file. Available sheets: {available_sheets}'
            )

        # Use only the "Today" sheet
        ws = wb["Today"]
        selected_sheet_name = "Today"

        # Look for headers in the first few rows
        for row_num in range(1, min(6, ws.max_row + 1)):
            temp_patient_id_col = None
            temp_remark_col = None
            temp_agent_name_col = None

            for col in range(1, ws.max_column + 1):
                cell_value = (
                    str(ws.cell(row=row_num, column=col).value or "").strip().lower()
                )
                cell_value_clean = (
                    cell_value.replace(" ", "")
                    .replace("_", "")
                    .replace("-", "")
                    .replace(".", "")
                )

                if (
                    "patient" in cell_value_clean and "id" in cell_value_clean
                ) or cell_value_clean == "pid":
                    temp_patient_id_col = col
                elif (
                    "remark" in cell_value_clean
                    or cell_value_clean == "remarks"
                    or "note" in cell_value_clean
                ):
                    # More flexible remark detection - also check for 'remarks' or 'note'
                    if not temp_remark_col:  # Only set if not already found
                        temp_remark_col = col
                elif "agent" in cell_value_clean and "name" in cell_value_clean:
                    temp_agent_name_col = col

            # If we found Patient ID and Remark (Agent Name is optional), use this header row
            if temp_patient_id_col and temp_remark_col:
                patient_id_col = temp_patient_id_col
                remark_col = temp_remark_col
                agent_name_col = temp_agent_name_col
                header_row = row_num
                break
            for col in range(1, ws.max_column + 1):
                cell_value = str(ws.cell(row=1, column=col).value or "").strip().lower()
                cell_value_clean = (
                    cell_value.replace(" ", "")
                    .replace("_", "")
                    .replace("-", "")
                    .replace(".", "")
                )

                if (
                    "patient" in cell_value_clean and "id" in cell_value_clean
                ) or cell_value_clean == "pid":
                    patient_id_col = col
                elif "remark" in cell_value_clean:
                    remark_col = col
                elif "agent" in cell_value_clean and "name" in cell_value_clean:
                    agent_name_col = col

        if not patient_id_col:
            raise Exception(
                f'Patient ID column not found in "Today" sheet. Please ensure the sheet contains a Patient ID column.'
            )

        if not remark_col:
            raise Exception(
                f'Remark column not found in "Today" sheet. Please ensure the sheet contains a Remark column.'
            )

        # Extract data - now returns list of records for each patient ID
        excel_data = {}
        data_start_row = header_row + 1
        for row in range(data_start_row, ws.max_row + 1):  # Skip header row
            patient_id_raw = ws.cell(row=row, column=patient_id_col).value
            remark_raw = ws.cell(row=row, column=remark_col).value
            agent_name_raw = (
                ws.cell(row=row, column=agent_name_col).value
                if agent_name_col
                else None
            )

            # Normalize Patient ID for consistent matching
            patient_id = normalize_patient_id(patient_id_raw) if patient_id_raw else ""

            # Ensure remark and agent_name are strings, handling None, empty strings, and whitespace
            # Convert None to empty string, then strip whitespace
            if remark_raw is None:
                remark = ""
            else:
                remark = str(remark_raw).strip() if str(remark_raw).strip() else ""

            if agent_name_raw is None:
                agent_name = ""
            else:
                agent_name = (
                    str(agent_name_raw).strip() if str(agent_name_raw).strip() else ""
                )

            if patient_id:  # Only add non-empty patient IDs
                if patient_id not in excel_data:
                    excel_data[patient_id] = []

                excel_data[patient_id].append(
                    {"remark": remark, "agent_name": agent_name}
                )

        # Store sheet name as metadata (will be removed in update_appointments_with_remarks)
        excel_data["_debug_sheet_name"] = selected_sheet_name

        return excel_data

    except Exception as e:
        raise Exception(f"Error processing Excel file: {str(e)}")


def process_remarks_appointments_excel(file_stream):
    """Read an appointments Excel and return list of appointment dicts with all columns.

    Only requires 'Pat ID' column. All other columns are preserved as-is.
    Checks all sheets to find the one with Pat ID column.
    """
    from openpyxl import load_workbook

    wb = load_workbook(file_stream)
    ws = None
    headers = []
    pat_id_col = None
    header_row = 1

    # Try all sheets to find the one with Pat ID column
    for sheet_name in wb.sheetnames:
        current_ws = wb[sheet_name]

        # Try to find header row (check first 5 rows)
        for row_num in range(1, min(6, current_ws.max_row + 1)):
            temp_headers = []
            for col in range(1, current_ws.max_column + 1):
                raw = current_ws.cell(row=row_num, column=col).value
                name = (str(raw or "")).strip()
                temp_headers.append(name)

            # Check if this row looks like headers (has a Pat ID column)
            for i, header in enumerate(temp_headers):
                header_lower = (
                    header.lower()
                    .replace(" ", "")
                    .replace("_", "")
                    .replace("-", "")
                    .replace(".", "")
                )
                # Check for various patterns: pat id, patient id, patientid, patid, etc.
                if (
                    "pat" in header_lower and "id" in header_lower
                ) or header_lower == "pid":
                    headers = temp_headers
                    header_row = row_num
                    pat_id_col = i + 1  # 1-based column index
                    ws = current_ws
                    break

            if pat_id_col:
                break

        if pat_id_col:
            break

    # If still not found, use active sheet and check again
    if pat_id_col is None:
        ws = wb.active
        headers = []
        for col in range(1, ws.max_column + 1):
            raw = ws.cell(row=1, column=col).value
            name = (str(raw or "")).strip()
            headers.append(name)

        for i, header in enumerate(headers):
            header_lower = (
                header.lower()
                .replace(" ", "")
                .replace("_", "")
                .replace("-", "")
                .replace(".", "")
            )
            if (
                "pat" in header_lower and "id" in header_lower
            ) or header_lower == "pid":
                pat_id_col = i + 1
                header_row = 1
                break

    if pat_id_col is None:
        # Provide helpful error message with found columns
        sheet_names = ", ".join(wb.sheetnames)
        found_columns = ", ".join([f"'{h}'" for h in headers if h]) or "none"
        raise Exception(
            f"Pat ID column not found in appointments Excel. Checked sheets: {sheet_names}. Found columns: {found_columns}. Please ensure there's a column containing 'Pat ID', 'Patient ID', or similar."
        )

    # Read all rows starting after the header row
    appointments = []
    data_start_row = header_row + 1
    for row in range(data_start_row, ws.max_row + 1):
        record = {}

        # Read all columns
        for col, header in enumerate(headers, 1):
            value = ws.cell(row=row, column=col).value
            record[header] = "" if value is None else str(value)

        # Normalize Patient ID using the same normalization function as remarks
        pat_id_value = record.get(headers[pat_id_col - 1], "")
        # Use normalize_patient_id for consistent matching with remarks file
        pid_normalized = normalize_patient_id(pat_id_value) if pat_id_value else ""
        # Store both normalized and original for maximum compatibility
        record["Pat ID"] = (
            pid_normalized if pid_normalized else str(pat_id_value).strip()
        )
        # Also store original for reference
        record["Pat ID Original"] = str(pat_id_value).strip() if pat_id_value else ""

        # Ensure Remark and Agent Name exist
        if "Remark" not in record:
            record["Remark"] = ""
        if "Agent Name" not in record:
            record["Agent Name"] = ""

        # Skip empty rows (no Pat ID)
        if pid_normalized or pat_id_value:
            appointments.append(record)

    return appointments


def update_appointments_with_remarks(appointments, excel_data):
    """Update appointments with remarks and agent names from Excel data based on Patient ID matching.
    Creates separate rows for each match when Patient ID appears multiple times."""
    updated_appointments = []
    updated_count = 0

    # Remove debug metadata if present
    excel_data.pop("_debug_sheet_name", None)

    # Create a comprehensive lookup dictionary with all possible Patient ID formats
    # Note: excel_data keys are already normalized from process_remarks_excel_file
    # But we'll create variations to handle any edge cases
    lookup_dict = {}

    # First, build lookup dictionary with all possible variations
    # Convert all keys to strings for consistent matching
    for pid, data_list in excel_data.items():
        if not pid:
            continue

        # Convert to string first for consistency
        pid_str_base = str(pid).strip()
        if not pid_str_base:
            continue

        # Store with string version (primary key)
        if pid_str_base not in lookup_dict:
            lookup_dict[pid_str_base] = []
        lookup_dict[pid_str_base].extend(data_list)

        # Also store with original key if it's different (for type matching)
        if pid != pid_str_base and pid not in lookup_dict:
            lookup_dict[pid] = []
            lookup_dict[pid].extend(data_list)

        # Store with .0 suffix removed (if it's a float string)
        if pid_str_base.endswith(".0"):
            pid_no_suffix = pid_str_base[:-2]
            if pid_no_suffix and pid_no_suffix not in lookup_dict:
                lookup_dict[pid_no_suffix] = []
            lookup_dict[pid_no_suffix].extend(data_list)

        # Store with .0 suffix added (in case appointments have it)
        if not pid_str_base.endswith(".0"):
            pid_with_suffix = f"{pid_str_base}.0"
            if pid_with_suffix not in lookup_dict:
                lookup_dict[pid_with_suffix] = []
            lookup_dict[pid_with_suffix].extend(data_list)

        # Re-normalize (in case there are any edge cases)
        # But only if it's different from what we already have
        renormalized = normalize_patient_id(pid) if pid else None
        if (
            renormalized
            and renormalized != pid_str_base
            and renormalized not in lookup_dict
        ):
            lookup_dict[renormalized] = []
            lookup_dict[renormalized].extend(data_list)

        # Also try normalizing the string version
        renormalized_str = normalize_patient_id(pid_str_base) if pid_str_base else None
        if (
            renormalized_str
            and renormalized_str != pid_str_base
            and renormalized_str not in lookup_dict
        ):
            lookup_dict[renormalized_str] = []
            lookup_dict[renormalized_str].extend(data_list)

    for appointment in appointments:
        # Get both normalized and original Patient ID
        patient_id_normalized = appointment.get("Pat ID", "")
        patient_id_original = appointment.get("Pat ID Original", "")
        # Fallback to normalized if original not available
        patient_id_raw = (
            patient_id_original if patient_id_original else patient_id_normalized
        )

        matches_found = False

        # Try multiple matching strategies
        match_keys_to_try = []

        if patient_id_normalized:
            # Strategy 1: Use the normalized version (primary)
            match_keys_to_try.append(patient_id_normalized)

        if patient_id_raw:
            # Strategy 2: Normalize the original (in case it wasn't normalized during reading)
            normalized_from_original = normalize_patient_id(patient_id_raw)
            if (
                normalized_from_original
                and normalized_from_original not in match_keys_to_try
            ):
                match_keys_to_try.append(normalized_from_original)

            # Strategy 3: Original string version
            pid_str = str(patient_id_raw).strip()
            if pid_str and pid_str not in match_keys_to_try:
                match_keys_to_try.append(pid_str)

            # Strategy 4: Remove .0 suffix if present
            if pid_str.endswith(".0"):
                pid_no_suffix = pid_str[:-2]
                if pid_no_suffix and pid_no_suffix not in match_keys_to_try:
                    match_keys_to_try.append(pid_no_suffix)

            # Strategy 5: Add .0 suffix (in case original doesn't have it)
            if not pid_str.endswith(".0"):
                pid_with_suffix = f"{pid_str}.0"
                if pid_with_suffix not in match_keys_to_try:
                    match_keys_to_try.append(pid_with_suffix)

        # Convert all match keys to strings for consistent comparison
        match_keys_to_try_str = [
            str(k).strip() if k else "" for k in match_keys_to_try if k
        ]
        # Also try the original keys (in case of type matching)
        match_keys_to_try_all = list(set(match_keys_to_try + match_keys_to_try_str))

        # Try all matching strategies
        for match_key in match_keys_to_try_all:
            if not match_key:
                continue
            # Try both the key as-is and as string
            match_found = False
            if match_key in lookup_dict:
                match_found = True
                lookup_key = match_key
            elif str(match_key).strip() in lookup_dict:
                match_found = True
                lookup_key = str(match_key).strip()

            if match_found:
                # Match found!
                for match_data in lookup_dict[lookup_key]:
                    new_appointment = appointment.copy()

                    # Remove any existing remark/Remark keys to avoid conflicts
                    keys_to_remove = [
                        k for k in new_appointment.keys() if k.lower() == "remark"
                    ]
                    for key in keys_to_remove:
                        del new_appointment[key]

                    # Ensure Remark and Agent Name are set as strings, handling None and empty values
                    remark_raw = match_data.get("remark", "")
                    if remark_raw is None:
                        remark_value = ""
                    else:
                        remark_value = str(remark_raw).strip()

                    agent_raw = match_data.get("agent_name", "")
                    if agent_raw is None:
                        agent_value = ""
                    else:
                        agent_value = str(agent_raw).strip()

                    # Explicitly set with uppercase keys
                    new_appointment["Remark"] = remark_value
                    new_appointment["Agent Name"] = agent_value
                    updated_appointments.append(new_appointment)
                    updated_count += 1
                    matches_found = True
                break  # Found a match, no need to try other keys

        # If no match was found, still include the appointment with empty remarks
        # This ensures all appointments are included in the output, even if they don't have matching remarks
        if not matches_found:
            new_appointment = appointment.copy()

            # Remove any existing remark/Remark keys to avoid conflicts
            keys_to_remove = [
                k for k in new_appointment.keys() if k.lower() == "remark"
            ]
            for key in keys_to_remove:
                del new_appointment[key]

            # Ensure Remark and Agent Name are set as empty strings for unmatched appointments
            new_appointment["Remark"] = ""
            new_appointment["Agent Name"] = ""
            updated_appointments.append(new_appointment)

    return updated_appointments, updated_count


def create_excel_from_appointments(appointments, filename):
    """Create Excel file from processed appointment data with all columns."""
    from openpyxl import Workbook
    import io

    wb = Workbook()
    ws = wb.active
    ws.title = "Appointment Data"

    if not appointments:
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        return excel_buffer

    # Union of all keys in stable order (first-seen across rows = matches source sheet order;
    # set-based union shuffles columns).
    headers = []
    seen_keys = set()
    for appointment in appointments:
        for key in appointment.keys():
            if key not in seen_keys:
                seen_keys.add(key)
                headers.append(key)

    # Put Pat ID, Insurance Name, Remark, and Agent Name at the end for visibility (same as other exports)
    for name in ("Pat ID", "Insurance Name", "Remark", "Agent Name"):
        if name in headers:
            headers.remove(name)
    headers.extend(
        ["Pat ID", "Insurance Name", "Remark", "Agent Name"]
    )

    # Header labels (Imagen fill/font applied after data rows are written)
    for col, header in enumerate(headers, 1):
        ws.cell(row=1, column=col, value=header)

    # Find "Time" column index for formatting
    time_col_idx = None
    for col, header in enumerate(headers, 1):
        if header.lower().strip() == "time":
            time_col_idx = col
            break

    # Format date function for Time column
    def format_time_value(time_val):
        """Format Time column value to MM/DD/YYYY format"""
        if not time_val or time_val == "":
            return ""
        try:
            # Convert to datetime if not already
            if isinstance(time_val, pd.Timestamp):
                date_obj = time_val
            elif isinstance(time_val, str):
                # Try to parse string date
                date_obj = pd.to_datetime(time_val, errors="coerce")
                if pd.isna(date_obj):
                    return str(time_val)  # Return original if can't parse
            else:
                date_obj = pd.to_datetime(time_val, errors="coerce")
                if pd.isna(date_obj):
                    return str(time_val)  # Return original if can't parse

            # Format as MM/DD/YYYY
            return date_obj.strftime("%m/%d/%Y")
        except (ValueError, TypeError, AttributeError):
            # If parsing fails, return as-is
            return str(time_val)

    # Add appointment data
    for row, appointment in enumerate(appointments, 2):
        for col, header in enumerate(headers, 1):
            value = appointment.get(header, "")

            # Ensure value is not None - convert to string if needed
            if value is None:
                value = ""
            elif not isinstance(value, str):
                value = str(value)

            # Format Time column if this is the Time column
            if time_col_idx and col == time_col_idx:
                value = format_time_value(value)

            # Write the value to the cell
            cell = ws.cell(row=row, column=col, value=value)

            # Set Time column format to text to preserve MM/DD/YYYY format
            if time_col_idx and col == time_col_idx and value:
                cell.number_format = "@"  # Text format

            # Ensure Remark and Agent Name columns are written as text
            if header in ["Remark", "Agent Name"] and value:
                cell.number_format = "@"  # Text format to preserve content

    _apply_imagen_openpyxl_worksheet(ws, headers)

    # Auto-adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter

        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass

        adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
        ws.column_dimensions[column_letter].width = adjusted_width

    # Save to memory
    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)
    excel_buffer.seek(0)

    return excel_buffer


@app.route("/upload_remarks", methods=["POST"])
def upload_remarks():
    global remarks_appointments_data, remarks_excel_data, remarks_appointments_filename, remarks_remarks_filename, remarks_result, remarks_updated_count

    appointments_file = request.files.get("appointments_file")
    remarks_file = request.files.get("remarks_file")

    # Require both Excel files
    if not appointments_file or appointments_file.filename == "":
        remarks_result = "❌ Error: Please upload the Appointments Excel file."
        return redirect("/comparison?tab=remarks")

    if not remarks_file or remarks_file.filename == "":
        remarks_result = "❌ Error: Please upload the Remarks Excel file."
        return redirect("/comparison?tab=remarks")

    try:
        # Process appointments Excel directly from memory
        appointments_filename_raw = secure_filename(appointments_file.filename)
        appointments_file.seek(0)  # Reset file pointer
        remarks_appointments_data = process_remarks_appointments_excel(
            appointments_file
        )
        remarks_appointments_filename = appointments_filename_raw

        # Process remarks Excel
        remarks_file.seek(0)  # Reset file pointer
        remarks_excel_data = process_remarks_excel_file(remarks_file)
        remarks_remarks_filename = secure_filename(remarks_file.filename)

        # Debug: Check what remarks data we have
        sample_remarks_count = 0
        sample_remarks_with_data = 0
        sample_patient_ids = []
        for pid, data_list in list(remarks_excel_data.items())[
            :10
        ]:  # Check first 10 patient IDs
            sample_patient_ids.append(str(pid))
            sample_remarks_count += len(data_list)
            for data in data_list:
                if data.get("remark") and str(data.get("remark")).strip():
                    sample_remarks_with_data += 1

        # Debug: Check appointment Patient IDs (both normalized and original)
        sample_appointment_pids = []
        sample_appointment_pids_orig = []
        for appt in remarks_appointments_data[:10]:  # Check first 10 appointments
            pid_norm = appt.get("Pat ID", "")
            pid_orig = appt.get("Pat ID Original", "")
            if pid_norm:
                sample_appointment_pids.append(str(pid_norm))
            if pid_orig:
                sample_appointment_pids_orig.append(str(pid_orig))

        # Update appointments with remarks
        updated_appointments, updated_count = update_appointments_with_remarks(
            remarks_appointments_data, remarks_excel_data
        )

        # Debug: Verify remarks were set
        remarks_set_count = 0
        for appt in updated_appointments[:10]:  # Check first 10 appointments
            if appt.get("Remark") and str(appt.get("Remark")).strip():
                remarks_set_count += 1

        # Format Insurance Note column to create Insurance Name column
        for appointment in updated_appointments:
            # Find Insurance Note column (case-insensitive search)
            insurance_note_value = None
            insurance_note_key = None

            for key, value in appointment.items():
                if key.lower().strip() == "insurance note":
                    insurance_note_key = key
                    insurance_note_value = value
                    break

            # Format the insurance note value using existing format_insurance_name function
            if insurance_note_value:
                # Handle None, empty string, or NaN values
                insurance_str = (
                    str(insurance_note_value).strip() if insurance_note_value else ""
                )
                if insurance_str and insurance_str.lower() not in ["nan", "none", ""]:
                    try:
                        # Extract insurance name from "from conversion carrier:" pattern (case-insensitive)
                        # Example 1: "from conversion carrier: <insurance_name> | Plan #684 | ..."
                        # Example 2: "2025-10-29 18:34:01 PT, By - 5240HSHINDE, Status - Eligible ] From conversion carrier: <insurance_name>"
                        # We want to extract only the insurance name after "from conversion carrier:" and before the first "|" (if present)
                        extracted_insurance_name = None

                        # Check for "from conversion carrier:" pattern (case-insensitive)
                        if "from conversion carrier:" in insurance_str.lower():
                            # Find the position of "from conversion carrier:" (case-insensitive)
                            import re

                            pattern_match = re.search(
                                r"from conversion carrier:\s*(.+?)(?:\s*\||$)",
                                insurance_str,
                                re.IGNORECASE,
                            )

                            if pattern_match:
                                # Extract the insurance name (everything after "from conversion carrier:" until "|" or end of string)
                                insurance_name = pattern_match.group(1).strip()
                                # Remove any trailing characters like "]" if present
                                insurance_name = insurance_name.rstrip(" ]|")
                                extracted_insurance_name = insurance_name
                            else:
                                # Fallback: Split by "|" to get only the part before the first pipe
                                parts = insurance_str.split(
                                    "|", 1
                                )  # Split only on first "|"
                                if len(parts) > 0:
                                    carrier_part = parts[0].strip()
                                    # Find "from conversion carrier:" in this part (case-insensitive)
                                    carrier_match = re.search(
                                        r"from conversion carrier:\s*(.+?)$",
                                        carrier_part,
                                        re.IGNORECASE,
                                    )
                                    if carrier_match:
                                        insurance_name = carrier_match.group(1).strip()
                                        insurance_name = insurance_name.rstrip(" ]|")
                                        extracted_insurance_name = insurance_name
                                    elif (
                                        "from conversion carrier:"
                                        in carrier_part.lower()
                                    ):
                                        # Extract everything after "from conversion carrier:"
                                        insurance_name = (
                                            carrier_part.split(":", 1)[1].strip()
                                            if ":" in carrier_part
                                            else carrier_part
                                        )
                                        insurance_name = insurance_name.rstrip(" ]|")
                                        extracted_insurance_name = insurance_name

                        # If we extracted a name, use it; otherwise use the full text
                        insurance_to_format = (
                            extracted_insurance_name
                            if extracted_insurance_name
                            else insurance_str
                        )

                        # Format the insurance name using existing function
                        formatted_insurance = format_insurance_name(insurance_to_format)
                        appointment["Insurance Name"] = (
                            formatted_insurance
                            if formatted_insurance
                            and not (
                                isinstance(formatted_insurance, float)
                                and pd.isna(formatted_insurance)
                            )
                            else ""
                        )
                    except Exception as e:
                        # If formatting fails, use empty string
                        appointment["Insurance Name"] = ""
                else:
                    appointment["Insurance Name"] = ""
            else:
                appointment["Insurance Name"] = ""

        # Update the global processed_appointments with the new data
        remarks_appointments_data = updated_appointments
        remarks_updated_count = updated_count

        # Build result message with debug info
        result_msg = f"✅ Successfully processed {len(remarks_appointments_data)} appointment(s) and updated {updated_count} appointment(s) with remarks and agent names. Insurance Name column added based on Insurance Note formatting."

        # Add debug information if matching rate is low
        if (
            updated_count < len(remarks_appointments_data) * 0.5
        ):  # Less than 50% matched
            unmatched_count = len(remarks_appointments_data) - updated_count
            result_msg += f"\n\n⚠️ Warning: Only {updated_count} out of {len(remarks_appointments_data)} appointments were matched with remarks."
            result_msg += f"\n🔍 Sample Patient IDs from Remarks file (normalized): {', '.join(sample_patient_ids[:5]) if sample_patient_ids else 'None'}"
            result_msg += f"\n🔍 Sample Patient IDs from Appointments file (normalized): {', '.join(sample_appointment_pids[:5]) if sample_appointment_pids else 'None'}"
            if sample_appointment_pids_orig:
                result_msg += f"\n🔍 Sample Patient IDs from Appointments file (original): {', '.join(sample_appointment_pids_orig[:5])}"
            result_msg += f"\n📊 Total unique Patient IDs in Remarks file: {len(remarks_excel_data)}"
            result_msg += f"\n💡 Tip: Check if Patient IDs in both files match exactly. Check the console/terminal for detailed debug output."

        remarks_result = result_msg

        return redirect("/comparison?tab=remarks")

    except Exception as e:
        remarks_result = f"❌ Error processing files: {str(e)}"
        return redirect("/comparison?tab=remarks")


@app.route("/download_remarks", methods=["POST"])
def download_remarks():
    global remarks_appointments_data, remarks_appointments_filename, remarks_remarks_filename, remarks_result, remarks_updated_count

    if not remarks_appointments_data:
        return jsonify({"error": "No data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Appointments Remarks {date_str}.xlsx"

    try:
        # Create Excel file
        excel_buffer = create_excel_from_appointments(
            remarks_appointments_data, filename
        )

        # Clear data after successful download
        remarks_appointments_data = None
        remarks_excel_data = None
        remarks_appointments_filename = None
        remarks_remarks_filename = None
        remarks_result = None
        remarks_updated_count = 0

        return send_file(
            excel_buffer,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_remarks", methods=["POST"])
def reset_remarks():
    global remarks_appointments_data, remarks_excel_data, remarks_appointments_filename, remarks_remarks_filename, remarks_result, remarks_updated_count
    # Explicitly do NOT touch other tool variables

    try:
        # Reset ONLY remarks tool variables
        remarks_appointments_data = None
        remarks_excel_data = None
        remarks_appointments_filename = None
        remarks_remarks_filename = None
        remarks_result = (
            "🔄 Remarks tool reset successfully! All files and data have been cleared."
        )
        remarks_updated_count = 0

        return redirect("/comparison?tab=remarks")

    except Exception as e:
        remarks_result = f"❌ Error resetting remarks tool: {str(e)}"
        return redirect("/comparison?tab=remarks")


@app.route("/upload_appointment_report", methods=["POST"])
def upload_appointment_report():
    global appointment_report_data, appointment_report_filename, appointment_report_result, appointment_report_output
    global airpay_step1_data, airpay_step2_data, airpay_step2_filename, airpay_step2_result
    global airpay_step3_data, airpay_step3_filename, airpay_step3_result
    global airpay_step4_data, airpay_step4_filename, airpay_step4_result

    from_airpay = request.form.get("from_airpay") == "1"
    saved_state = None
    if from_airpay:
        if not airpay_step1_data:
            airpay_step2_result = (
                "❌ Error: Complete Step 1 (AirPay Appointments CSV) first."
            )
            return redirect("/comparison?tab=airpay")
        saved_state = (
            appointment_report_data,
            appointment_report_filename,
            appointment_report_result,
            appointment_report_output,
        )

    def _finish_appointment_upload():
        global appointment_report_data, appointment_report_filename, appointment_report_result, appointment_report_output
        global airpay_step2_data, airpay_step2_filename, airpay_step2_result
        global airpay_step3_data, airpay_step3_filename, airpay_step3_result
        global airpay_step4_data, airpay_step4_filename, airpay_step4_result
        if from_airpay:
            ok = (
                appointment_report_data is not None
                and appointment_report_result
                and "error" not in str(appointment_report_result).lower()
            )
            if ok:
                airpay_step2_data = {}
                for sheet_name, sheet_df in appointment_report_data.items():
                    df_out = sheet_df.copy(deep=True)
                    rename_map = {}
                    for col in df_out.columns:
                        if str(col).strip().lower() == "patient id":
                            rename_map[col] = "(PMS) Patient ID"
                    if rename_map:
                        df_out = df_out.rename(columns=rename_map)
                    df_out = _airpay_step2_add_payer_columns(df_out)
                    airpay_step2_data[sheet_name] = df_out
                airpay_step2_filename = appointment_report_filename
                airpay_step2_result = appointment_report_result
                airpay_step3_data = None
                airpay_step3_filename = None
                airpay_step3_result = None
                airpay_step4_data = None
                airpay_step4_filename = None
                airpay_step4_result = None
            else:
                airpay_step2_result = (
                    appointment_report_result
                    or "❌ Error processing Appointment Report"
                )
            if saved_state is not None:
                (
                    appointment_report_data,
                    appointment_report_filename,
                    appointment_report_result,
                    appointment_report_output,
                ) = saved_state
            return redirect("/comparison?tab=airpay")
        return redirect("/comparison?tab=appointment")

    if "file" not in request.files:
        appointment_report_result = "❌ Error: No file provided"
        return _finish_appointment_upload()

    file = request.files["file"]
    if file.filename == "":
        appointment_report_result = "❌ Error: No file selected"
        return _finish_appointment_upload()

    try:
        # Get filename without saving to disk
        filename = secure_filename(file.filename)

        # Read Excel file directly from memory (no disk storage) WITHOUT headers
        # We'll find and set the header row in Step 1
        file.seek(0)  # Reset file pointer to beginning
        excel_data = pd.read_excel(
            file, sheet_name=None, engine="openpyxl", header=None
        )

        # Store raw data - we'll process headers in Step 1
        cleaned_data = {}
        for sheet_name, df in excel_data.items():
            # Convert all column names to strings (they'll be 0, 1, 2, etc. since header=None)
            df.columns = [str(i) for i in range(len(df.columns))]
            cleaned_data[sheet_name] = df

        # Process all sheets - format both Primary and Secondary insurance columns
        processed_sheets = {}
        zero_id_rows_by_sheet = (
            {}
        )  # Store zero ID rows per sheet (before duplicate removal)
        total_rows_processed = 0
        output_lines = []
        output_lines.append("=" * 70)
        output_lines.append(
            "PROCESSING APPOINTMENT REPORT - FORMATTING INSURANCE COLUMNS"
        )
        output_lines.append("=" * 70)
        output_lines.append("")

        for sheet_name, df in cleaned_data.items():
            output_lines.append(f"📋 Processing sheet: {sheet_name}")
            output_lines.append(
                f"   Original shape: {df.shape[0]} rows × {df.shape[1]} columns"
            )

            # Step 1: Find header row, set it as column names, then delete rows before header and last 7 rows
            output_lines.append("")
            output_lines.append(f"   🔧 Step 1: Row cleanup and header detection...")
            df_processed = df.copy()
            rows_before_cleanup = len(df_processed)

            # First, try to find the actual header row by looking for common column names
            # Common column names to look for: Office Name, Patient ID, Dental Primary Ins Carr, etc.
            header_row_index = None
            common_header_keywords = [
                "office name",
                "patient id",
                "pat id",
                "dental primary",
                "dental secondary",
                "appt date",
                "appointment date",
                "remark",
                "agent name",
                "time",
            ]

            # Check first 10 rows to find the header row
            for idx in range(min(10, len(df_processed))):
                row_values = []
                for col_idx in df_processed.columns:
                    val = df_processed.iloc[idx][col_idx]
                    row_values.append(str(val).lower().strip() if pd.notna(val) else "")
                # Count how many common keywords are found in this row
                matches = sum(
                    1
                    for val in row_values
                    if any(keyword in val for keyword in common_header_keywords)
                )
                # If we find at least 3 matches, this is likely the header row
                if matches >= 3:
                    header_row_index = idx
                    output_lines.append(f"   🔍 Found header row at index {idx}")
                    break

            if header_row_index is not None and header_row_index >= 0:
                # Set the header row as column names
                new_columns = []
                for col_idx in df_processed.columns:
                    val = df_processed.iloc[header_row_index][col_idx]
                    col_name = (
                        str(val).strip()
                        if pd.notna(val) and str(val).strip() != ""
                        else f"Unnamed_{col_idx}"
                    )
                    new_columns.append(col_name)
                df_processed.columns = new_columns
                # Delete all rows up to and including the header row
                df_processed = df_processed.iloc[header_row_index + 1 :].reset_index(
                    drop=True
                )
                # Remove "Unnamed:" columns if any (but keep columns that are actually named "Unnamed_X")
                df_processed = df_processed.loc[
                    :,
                    ~df_processed.columns.str.contains(
                        "^Unnamed:", na=False, regex=True
                    ),
                ]
                output_lines.append(
                    f"   ✅ Set row {header_row_index + 1} as headers and deleted {header_row_index + 1} rows from top"
                )
            elif header_row_index == 0:
                # Header is in the first row, set it as column names
                new_columns = []
                for col_idx in df_processed.columns:
                    val = df_processed.iloc[0][col_idx]
                    col_name = (
                        str(val).strip()
                        if pd.notna(val) and str(val).strip() != ""
                        else f"Unnamed_{col_idx}"
                    )
                    new_columns.append(col_name)
                df_processed.columns = new_columns
                # Delete the header row (first row)
                df_processed = df_processed.iloc[1:].reset_index(drop=True)
                # Remove "Unnamed:" columns if any
                df_processed = df_processed.loc[
                    :,
                    ~df_processed.columns.str.contains(
                        "^Unnamed:", na=False, regex=True
                    ),
                ]
                output_lines.append(
                    f"   ✅ Set first row as headers and deleted header row"
                )
            else:
                # Couldn't find header row, try to delete first 3 rows but keep current structure
                if len(df_processed) > 3:
                    df_processed = df_processed.iloc[3:].reset_index(drop=True)
                    output_lines.append(
                        f"   ⚠️  Could not identify header row, deleted first 3 rows by default"
                    )
                elif len(df_processed) > 0:
                    rows_deleted = len(df_processed)
                    df_processed = df_processed.iloc[rows_deleted:].reset_index(
                        drop=True
                    )
                    output_lines.append(
                        f"   ⚠️  Deleted {rows_deleted} row(s) from top (less than 3 rows available)"
                    )
                else:
                    output_lines.append(f"   ⚠️  Sheet is empty, skipping row deletion")

            # Delete specified columns from output file
            columns_to_delete = [
                "Appointment ID",
                "Appointment Time",
                "Appointment Length (min)",
                "Appointment Status",
                "Operatory ID",
                "Operatory Name",
                "Chart#",
                "Patient Balance",
                "Medical Primary Ins Carr",
                "Medical Secondary Ins Carr",
                "Pref Provider",
                "Procedure (Code  Th  Surf  Descr)",
                "Appointment Notes",
                "Created On",
                "Created By",
            ]

            columns_deleted = []
            columns_not_found = []

            for col_to_delete in columns_to_delete:
                found = False
                col_to_delete_normalized = re.sub(
                    r"\s+", " ", str(col_to_delete).strip().lower()
                )

                # Try exact match first
                if col_to_delete in df_processed.columns:
                    df_processed = df_processed.drop(columns=[col_to_delete])
                    columns_deleted.append(col_to_delete)
                    found = True
                else:
                    # Try case-insensitive and flexible whitespace matching
                    for col in df_processed.columns:
                        col_normalized = re.sub(r"\s+", " ", str(col).strip().lower())
                        if col_normalized == col_to_delete_normalized:
                            df_processed = df_processed.drop(columns=[col])
                            columns_deleted.append(col)
                            found = True
                            break

                if not found:
                    columns_not_found.append(col_to_delete)

            if columns_deleted:
                output_lines.append(
                    f"   ✅ Deleted {len(columns_deleted)} column(s): {', '.join(columns_deleted[:5])}"
                )
                if len(columns_deleted) > 5:
                    output_lines.append(
                        f"      ... and {len(columns_deleted) - 5} more columns"
                    )
            if columns_not_found:
                output_lines.append(
                    f"   ⚠️  Could not find {len(columns_not_found)} column(s) to delete: {', '.join(columns_not_found[:3])}"
                )
                if len(columns_not_found) > 3:
                    output_lines.append(
                        f"      ... and {len(columns_not_found) - 3} more columns"
                    )

            # Delete last 7 rows from bottom
            if len(df_processed) > 7:
                df_processed = df_processed.iloc[:-7].reset_index(drop=True)
                output_lines.append(f"   ✅ Deleted last 7 rows from bottom")
            elif len(df_processed) > 0:
                rows_deleted_from_bottom = len(df_processed)
                df_processed = df_processed.iloc[:0].reset_index(drop=True)
                output_lines.append(
                    f"   ⚠️  Deleted {rows_deleted_from_bottom} row(s) from bottom (less than 7 rows available)"
                )
            else:
                output_lines.append(f"   ℹ️  No rows available to delete from bottom")

            rows_after_cleanup = len(df_processed)
            output_lines.append(
                f"   Shape after cleanup: {rows_after_cleanup} rows × {df_processed.shape[1]} columns"
            )

            # Reorder columns to place Provider Name in column B (after Office Name)
            if (
                "Office Name" in df_processed.columns
                and "Provider Name" in df_processed.columns
            ):
                # Get all columns
                all_cols = list(df_processed.columns)
                # Remove Provider Name from its current position
                all_cols.remove("Provider Name")
                # Find Office Name position
                office_name_idx = all_cols.index("Office Name")
                # Insert Provider Name right after Office Name (column B)
                all_cols.insert(office_name_idx + 1, "Provider Name")
                # Reorder the dataframe
                df_processed = df_processed[all_cols]
                output_lines.append(
                    f"   ✅ Reordered columns: Provider Name placed in column B (after Office Name)"
                )

            # Show column names for verification
            if len(df_processed.columns) > 0:
                output_lines.append(
                    f"   Column names: {', '.join(list(df_processed.columns[:10]))}"
                )
                if len(df_processed.columns) > 10:
                    output_lines.append(
                        f"   ... and {len(df_processed.columns) - 10} more columns"
                    )
            output_lines.append("")

            # Find the Patient ID column (case-insensitive search)
            patient_id_col = None
            for col in df_processed.columns:
                col_lower = col.lower().strip().replace(" ", "").replace("_", "")
                if ("patient" in col_lower or "pat" in col_lower) and "id" in col_lower:
                    patient_id_col = col
                    break

            # Find the insurance columns (case-insensitive search)
            primary_col = None
            secondary_col = None

            for col in df_processed.columns:
                col_lower = col.lower().strip()
                if (
                    "dental" in col_lower
                    and "primary" in col_lower
                    and "ins" in col_lower
                ):
                    primary_col = col
                elif (
                    "dental" in col_lower
                    and "secondary" in col_lower
                    and "ins" in col_lower
                ):
                    secondary_col = col

            # Step 2: Format insurance names
            output_lines.append("")
            output_lines.append(f"   📝 Step 2: Formatting insurance names...")
            formatted_primary = 0
            formatted_secondary = 0

            if primary_col:
                # Format primary insurance column
                df_processed[primary_col] = df_processed[primary_col].apply(
                    format_insurance_name
                )
                formatted_primary = df_processed[primary_col].notna().sum()
                output_lines.append(
                    f"   ✅ Formatted '{primary_col}' column ({formatted_primary} entries)"
                )
            else:
                output_lines.append(f"   ⚠️  'Dental Primary Ins Carr' column not found")

            if secondary_col:
                # Format secondary insurance column
                df_processed[secondary_col] = df_processed[secondary_col].apply(
                    format_insurance_name
                )
                formatted_secondary = df_processed[secondary_col].notna().sum()
                output_lines.append(
                    f"   ✅ Formatted '{secondary_col}' column ({formatted_secondary} entries)"
                )
            else:
                output_lines.append(
                    f"   ⚠️  'Dental Secondary Ins Carr' column not found"
                )

            # Extract zero ID rows BEFORE duplicate removal (to preserve duplicates in Zero ID sheet)
            if patient_id_col:

                def is_zero_id(val):
                    if pd.isna(val):
                        return False
                    try:
                        float_val = float(val)
                        return float_val == 0.0
                    except (ValueError, TypeError):
                        str_val = str(val).strip()
                        return (
                            str_val == "0"
                            or str_val == "0.0"
                            or str_val.lower() == "zero"
                        )

                zero_id_mask = df_processed[patient_id_col].apply(is_zero_id)
                zero_id_df = df_processed[zero_id_mask].copy()

                if len(zero_id_df) > 0:
                    # Store zero ID rows for this sheet (before duplicate removal)
                    zero_id_rows_by_sheet[sheet_name] = zero_id_df
                    # Remove zero ID rows from df_processed before duplicate removal
                    df_processed = df_processed[~zero_id_mask].copy()
                    output_lines.append(
                        f"   📋 Extracted {len(zero_id_df)} row(s) with Patient ID = 0 (will be added to 'Zero ID' sheet without duplicate removal)"
                    )

            # Step 3: Remove duplicates based on Patient ID + Primary Insurance
            duplicates_removed = 0
            if patient_id_col and primary_col:
                output_lines.append("")
                output_lines.append(
                    f"   🔍 Step 3: Checking for duplicate Patient IDs..."
                )

                # Normalize Patient IDs for comparison
                df_processed["_normalized_patient_id"] = df_processed[
                    patient_id_col
                ].apply(normalize_patient_id)

                # Find duplicates
                rows_before = len(df_processed)

                # Group by normalized Patient ID and Primary Insurance
                # Keep only first occurrence when Patient ID + Primary Insurance are the same
                df_processed = df_processed.drop_duplicates(
                    subset=["_normalized_patient_id", primary_col], keep="first"
                )

                # Remove the temporary normalized column
                df_processed = df_processed.drop(columns=["_normalized_patient_id"])

                rows_after = len(df_processed)
                duplicates_removed = rows_before - rows_after

                if duplicates_removed > 0:
                    output_lines.append(
                        f"   ✅ Removed {duplicates_removed} duplicate record(s) with same Patient ID and same insurance"
                    )
                    output_lines.append(
                        f"   ℹ️  Kept records with same Patient ID but different insurance names"
                    )
                else:
                    output_lines.append(
                        f"   ℹ️  No duplicates found (or all duplicates have different insurance)"
                    )
            elif patient_id_col:
                output_lines.append(
                    f"   ⚠️  Cannot check duplicates: Primary insurance column not found"
                )
            else:
                output_lines.append(
                    f"   ⚠️  Cannot check duplicates: Patient ID column not found"
                )

                # Show sample data (first 5 rows)
                output_lines.append("")
                output_lines.append(f"   Sample of formatted data (first 5 rows):")
                sample_df = df_processed.head(5)
                output_lines.append(sample_df.to_string(index=False))

            processed_sheets[sheet_name] = df_processed
            total_rows_processed += len(df_processed)
            output_lines.append("")
            output_lines.append(
                f"   Final shape: {df_processed.shape[0]} rows × {df_processed.shape[1]} columns"
            )
            output_lines.append("")

        # Create "Zero ID" sheet with rows where Patient ID is 0 (using pre-extracted rows, duplicates preserved)
        output_lines.append("")
        output_lines.append("=" * 70)
        output_lines.append("CREATING 'ZERO ID' SHEET")
        output_lines.append("=" * 70)

        # Use pre-extracted zero ID rows (before duplicate removal, so duplicates are preserved)
        if zero_id_rows_by_sheet:
            zero_id_rows_list = []
            for sheet_name, zero_id_df in zero_id_rows_by_sheet.items():
                zero_id_rows_list.append(zero_id_df)
                output_lines.append(
                    f"   Found {len(zero_id_df)} row(s) with Patient ID = 0 in sheet '{sheet_name}' (duplicates preserved)"
                )

            # Combine all zero ID rows from all sheets
            zero_id_combined = pd.concat(zero_id_rows_list, ignore_index=True)
            processed_sheets["Zero ID"] = zero_id_combined
            output_lines.append(
                f"   ✅ Created 'Zero ID' sheet with {len(zero_id_combined)} total row(s) (duplicates NOT removed)"
            )
        else:
            output_lines.append(
                f"   ℹ️  No rows with Patient ID = 0 found, skipping 'Zero ID' sheet creation"
            )

        # Set "No insurance" for rows where "Dental Primary Ins Carr" is blank (keep in main sheet)
        output_lines.append("")
        output_lines.append("=" * 70)
        output_lines.append("SETTING 'NO INSURANCE' FOR BLANK ROWS")
        output_lines.append("=" * 70)

        total_no_ins_rows = 0

        for sheet_name, df_sheet in processed_sheets.items():
            # Skip special sheets
            if sheet_name == "Zero ID":
                continue

            # Find "Dental Primary Ins Carr" column in this sheet (case-insensitive)
            primary_ins_col = None
            for col in df_sheet.columns:
                col_lower = str(col).lower().strip()
                if (
                    "dental" in col_lower
                    and "primary" in col_lower
                    and "ins" in col_lower
                ):
                    primary_ins_col = col
                    break

            if primary_ins_col:
                # Find rows where "Dental Primary Ins Carr" is blank/empty
                # Check for: NaN, empty string, whitespace-only strings
                def is_blank_insurance(val):
                    if pd.isna(val):
                        return True
                    str_val = str(val).strip()
                    return str_val == "" or str_val.lower() in [
                        "none",
                        "n/a",
                        "na",
                        "null",
                    ]

                no_ins_mask = df_sheet[primary_ins_col].apply(is_blank_insurance)
                no_ins_count = no_ins_mask.sum()

                if no_ins_count > 0:
                    # Set "No insurance" for blank rows (keep them in main sheet)
                    df_sheet.loc[no_ins_mask, primary_ins_col] = "No insurance"
                    processed_sheets[sheet_name] = df_sheet
                    total_no_ins_rows += no_ins_count
                    output_lines.append(
                        f"   ✅ Set 'No insurance' for {no_ins_count} row(s) with blank 'Dental Primary Ins Carr' in sheet '{sheet_name}'"
                    )
            else:
                output_lines.append(
                    f"   ⚠️  'Dental Primary Ins Carr' column not found in sheet '{sheet_name}', skipping"
                )

        if total_no_ins_rows > 0:
            output_lines.append(
                f"   ✅ Total rows updated with 'No insurance': {total_no_ins_rows}"
            )
        else:
            output_lines.append(
                f"   ℹ️  No rows with blank 'Dental Primary Ins Carr' found"
            )

        output_lines.append("")
        output_lines.append("=" * 70)
        output_lines.append("PROCESSING COMPLETE!")
        output_lines.append("=" * 70)

        # Update global variables
        appointment_report_data = processed_sheets
        appointment_report_filename = filename
        appointment_report_output = "\n".join(output_lines)

        # Count sheets processed
        sheets_count = len(processed_sheets)
        appointment_report_result = f"✅ Processing complete! Formatted insurance columns in {sheets_count} sheet(s). Total rows processed: {total_rows_processed}"

        return _finish_appointment_upload()

    except Exception as e:
        appointment_report_result = f"❌ Error processing file: {str(e)}"
        appointment_report_output = f"Error: {str(e)}"
        return _finish_appointment_upload()


@app.route("/download_appointment_report", methods=["POST"])
def download_appointment_report():
    global appointment_report_data, appointment_report_filename, appointment_report_result, appointment_report_output

    if not appointment_report_data:
        return jsonify({"error": "No data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Formatted Appointment Report {date_str}.xlsx"

    try:
        # Create a temporary file
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in appointment_report_data.items():
                    df_clean = df.copy()

                    # Format date columns to MM/DD/YYYY format (flexible column name search)
                    for col in df_clean.columns:
                        col_lower = (
                            col.lower().strip().replace(" ", "").replace("_", "")
                        )
                        # Check for date columns
                        if "date" in col_lower or "time" in col_lower:
                            # Convert dates to MM/DD/YYYY format
                            def format_date(date_val):
                                if pd.isna(date_val) or date_val == "":
                                    return ""
                                try:
                                    # Convert to datetime if not already
                                    if isinstance(date_val, pd.Timestamp):
                                        date_obj = date_val
                                    elif isinstance(date_val, str):
                                        # Try to parse string date
                                        date_obj = pd.to_datetime(
                                            date_val, errors="coerce"
                                        )
                                        if pd.isna(date_obj):
                                            return str(
                                                date_val
                                            )  # Return original if can't parse
                                    else:
                                        date_obj = pd.to_datetime(
                                            date_val, errors="coerce"
                                        )
                                        if pd.isna(date_obj):
                                            return str(
                                                date_val
                                            )  # Return original if can't parse

                                    # Format as MM/DD/YYYY
                                    return date_obj.strftime("%m/%d/%Y")
                                except (ValueError, TypeError, AttributeError):
                                    # If parsing fails, return as-is
                                    return str(date_val)

                            # Format dates and convert column to string type to prevent Excel auto-formatting
                            df_clean[col] = df_clean[col].apply(format_date)
                            df_clean[col] = df_clean[col].astype(str)

                    df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df_clean)

            # Clear data after successful download
            appointment_report_data = None
            appointment_report_filename = None
            appointment_report_result = None
            appointment_report_output = ""

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            # Clean up temporary file
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_appointment_report", methods=["POST"])
def reset_appointment_report():
    global appointment_report_data, appointment_report_filename, appointment_report_result, appointment_report_output
    # Explicitly do NOT touch other tool variables

    try:
        # Reset ONLY appointment report tool variables
        appointment_report_data = None
        appointment_report_filename = None
        appointment_report_result = "🔄 Appointment report formatting tool reset successfully! All files and data have been cleared."
        appointment_report_output = ""

        return redirect("/comparison?tab=appointment")

    except Exception as e:
        appointment_report_result = (
            f"❌ Error resetting appointment report formatting tool: {str(e)}"
        )
        return redirect("/comparison?tab=appointment")


@app.route("/upload_smart_assist", methods=["POST"])
def upload_smart_assist():
    global smart_assist_data, smart_assist_filename, smart_assist_result, smart_assist_output
    global airpay_step3_data, airpay_step4_data, airpay_step4_filename, airpay_step4_result

    from_airpay = request.form.get("from_airpay") == "1"
    saved_state = None
    if from_airpay:
        if not airpay_step3_data:
            airpay_step4_result = (
                "❌ Error: Complete Step 3 (Conversion Report) first."
            )
            return redirect("/comparison?tab=airpay")
        saved_state = (
            smart_assist_data,
            smart_assist_filename,
            smart_assist_result,
            smart_assist_output,
        )

    def _finish_smart_assist_upload():
        global smart_assist_data, smart_assist_filename, smart_assist_result, smart_assist_output
        global airpay_step4_data, airpay_step4_filename, airpay_step4_result
        if from_airpay:
            ok = (
                smart_assist_data is not None
                and smart_assist_result
                and "error" not in str(smart_assist_result).lower()
                and "processing complete" in str(smart_assist_result).lower()
            )
            if ok:
                airpay_rename = {
                    "provider": "Provider Name",
                    "patient id": "(PMS) Patient ID",
                }
                airpay_step4_data = {}
                for sheet_name, sheet_df in smart_assist_data.items():
                    df_out = sheet_df.copy(deep=True)
                    rename_map = {}
                    for col in df_out.columns:
                        key = str(col).strip().lower()
                        if key in airpay_rename:
                            rename_map[col] = airpay_rename[key]
                    if rename_map:
                        df_out = df_out.rename(columns=rename_map)
                    df_out = _airpay_step2_add_payer_columns(df_out)
                    airpay_step4_data[sheet_name] = df_out
                airpay_step4_filename = smart_assist_filename
                airpay_step4_result = smart_assist_result
            else:
                airpay_step4_result = (
                    smart_assist_result or "❌ Error processing Smart Assist Report"
                )
            if saved_state is not None:
                (
                    smart_assist_data,
                    smart_assist_filename,
                    smart_assist_result,
                    smart_assist_output,
                ) = saved_state
            return redirect("/comparison?tab=airpay")
        return redirect("/comparison?tab=smartassist")

    if "file" not in request.files:
        smart_assist_result = "❌ Error: No file provided"
        return _finish_smart_assist_upload()

    file = request.files["file"]
    if file.filename == "":
        smart_assist_result = "❌ Error: No file selected"
        return _finish_smart_assist_upload()

    try:
        filename = secure_filename(file.filename)
        file.seek(0)

        # Read raw Excel data without headers first to analyze structure
        from openpyxl import load_workbook

        wb = load_workbook(file)

        processed_sheets = {}
        output_lines = []
        output_lines.append("=" * 70)
        output_lines.append("PROCESSING SMART ASSIST REPORT - ADVANCED FORMATTING")
        output_lines.append("=" * 70)
        output_lines.append("")

        for sheet_name in wb.sheetnames:
            output_lines.append(f"📋 Processing sheet: {sheet_name}")
            ws = wb[sheet_name]

            # Step 1: Read all data as raw values
            all_rows = []
            for row in ws.iter_rows(values_only=True):
                all_rows.append(row)

            output_lines.append(f"   Original rows: {len(all_rows)}")

            # Step 2: Find header rows (rows that look like headers)
            header_rows = []
            header_indices = []

            for idx, row in enumerate(all_rows):
                # Check if row looks like a header (has text values, not mostly empty)
                if row and any(row):
                    non_empty_count = sum(
                        1
                        for cell in row
                        if cell is not None and str(cell).strip() != ""
                    )
                    # If more than 30% of cells are filled, could be a header or data row
                    if non_empty_count > 0:
                        # Check if it looks like a header (contains common header keywords)
                        row_text = " ".join(
                            [str(cell).lower() for cell in row if cell is not None]
                        )
                        # Look for header patterns
                        if any(
                            keyword in row_text
                            for keyword in [
                                "patient",
                                "name",
                                "date",
                                "time",
                                "insurance",
                                "carrier",
                                "id",
                                "appt",
                            ]
                        ):
                            # Check if next few rows are data (to confirm this is a header)
                            is_likely_header = False

                            # First occurrence or significant gap from last header
                            if not header_indices or (idx - header_indices[-1]) > 5:
                                is_likely_header = True

                            if is_likely_header:
                                header_rows.append(row)
                                header_indices.append(idx)

            output_lines.append(
                f"   Found {len(header_rows)} potential header row(s) at positions: {header_indices}"
            )

            # Step 3: Use the first valid header row
            if not header_rows:
                output_lines.append(
                    f"   ⚠️  No valid header row found, using first row as header"
                )
                header_row = all_rows[0] if all_rows else []
                data_start_idx = 1
            else:
                header_row = header_rows[0]
                data_start_idx = header_indices[0] + 1

            # Clean header row - remove None and empty strings
            headers = []
            for cell in header_row:
                if cell is not None and str(cell).strip() != "":
                    headers.append(str(cell).strip())
                else:
                    headers.append(f"Column_{len(headers)}")

            output_lines.append(f"   Headers identified: {len(headers)} columns")

            # Step 4: Collect all data rows (skip blank rows and intermediate header rows)
            data_rows = []
            blank_rows_removed = 0
            duplicate_headers_removed = 0
            summary_rows_removed = 0

            # Find PATID column index in header for tracking
            patid_col_idx = None
            for col_idx, header_cell in enumerate(headers):
                if (
                    header_cell
                    and str(header_cell)
                    .lower()
                    .strip()
                    .replace(" ", "")
                    .replace("_", "")
                    == "patid"
                ):
                    patid_col_idx = col_idx
                    break

            for idx in range(data_start_idx, len(all_rows)):
                row = all_rows[idx]

                # Skip completely blank rows
                if not row or all(
                    cell is None or str(cell).strip() == "" for cell in row
                ):
                    blank_rows_removed += 1
                    continue

                # Skip rows that look like duplicate headers (middle section headers)
                # IMPORTANT: Only remove rows that are EXACT header matches, not rows with patient data
                row_text = " ".join(
                    [str(cell).lower() for cell in row if cell is not None]
                )
                is_duplicate_header = False

                # Check if this row matches any header pattern - BUT only if it has NO patient data
                if (
                    idx in header_indices[1:]
                ):  # This row was identified as a header during header detection
                    # Double-check: if it has a valid Patient ID, it's NOT a header, it's data!
                    if (
                        not patid_col_idx
                        or patid_col_idx >= len(row)
                        or not row[patid_col_idx]
                    ):
                        is_duplicate_header = True
                        duplicate_headers_removed += 1
                        continue

                # Additional check: if row EXACTLY matches header row, skip it
                # Changed from 50% match to 100% match to avoid removing valid data
                if len(row) == len(header_row):
                    matches = sum(
                        1 for i, cell in enumerate(row) if cell == header_row[i]
                    )
                    if matches == len(
                        header_row
                    ):  # Changed from > 50% to 100% exact match
                        is_duplicate_header = True
                        duplicate_headers_removed += 1
                        continue

                # Skip summary/total rows
                # Check first few cells for total/summary indicators
                first_cells_text = " ".join(
                    [str(cell).lower().strip() for cell in row[:3] if cell is not None]
                )

                if any(
                    pattern in first_cells_text
                    for pattern in [
                        "total appointments for office",
                        "office :",
                        "office:",
                        "grand total",
                    ]
                ):
                    summary_rows_removed += 1
                    continue

                # Valid data row - add it
                data_rows.append(row)

            output_lines.append(f"   ✅ Removed {blank_rows_removed} blank row(s)")
            output_lines.append(
                f"   ✅ Removed {duplicate_headers_removed} duplicate header row(s)"
            )
            output_lines.append(
                f"   ✅ Removed {summary_rows_removed} summary/total row(s)"
            )
            output_lines.append(f"   Data rows collected: {len(data_rows)}")

            # Step 5: Create DataFrame with consolidated data
            if not data_rows:
                output_lines.append(f"   ⚠️  No data rows found in sheet")
                continue

            # Ensure all rows have same length as headers
            normalized_rows = []
            for row in data_rows:
                if len(row) < len(headers):
                    # Pad with None
                    row = list(row) + [None] * (len(headers) - len(row))
                elif len(row) > len(headers):
                    # Trim
                    row = row[: len(headers)]
                normalized_rows.append(row)

            df = pd.DataFrame(normalized_rows, columns=headers)

            # Step 6: Remove "Unnamed:" columns
            df.columns = df.columns.astype(str)
            df = df.loc[:, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)]
            df = df.loc[:, ~df.columns.str.startswith("Column_")]

            # Step 7: Remove any remaining rows that are all NaN
            df = df.dropna(how="all")

            output_lines.append(
                f"   Cleaned shape: {df.shape[0]} rows × {df.shape[1]} columns"
            )

            # Step 8: Build standardized output with requested columns
            standard_columns = [
                "Office Name",
                "Provider",
                "Appointment Date",
                "Patient ID",
                "Patient Name",
                "Dental Primary Ins Carr",
                "Dental Secondary Ins Carr",
                "OON 20%",
                "Received date",
                "Source",
                "Status Code",
                "Comment",
                "Plan Name",
                "Plan Number",
                "Group Number",
                "Category",
                "Agent Name",
                "Shift",
                "Supervisor",
                "Work Date",
                "Remark",
                "Priority Status",
                "Auditor",
                "QC Agent",
                "QC Status",
                "QC Comments",
                "QC Date",
                "Agent 1",
                "Remark 1",
            ]
            output_lines.append(
                f"   Standardizing to {len(standard_columns)} predefined column(s)"
            )

            # Helper to fuzzy-find a column by keywords
            def find_col(keywords):
                for col in df.columns:
                    col_norm = col.lower().strip().replace(" ", "").replace("_", "")
                    if all(k in col_norm for k in keywords):
                        return col
                return None

            office_col = find_col(["office"])
            appt_date_col = find_col(["appt", "date"]) or find_col(
                ["appointment", "date"]
            )
            patid_col = find_col(["patid"]) or find_col(["patient", "id"])
            last_name_col = find_col(["patient", "last"]) or find_col(["last", "name"])
            first_name_col = find_col(["patient", "first"]) or find_col(
                ["first", "name"]
            )
            chart_col = find_col(["chart"])
            provider_col = find_col(["provider"]) or find_col(["dr"])
            received_date_col = find_col(["received", "date"])
            source_col = find_col(["source"])
            type_col = find_col(["type"])
            status_code_col = find_col(["status", "code"]) or find_col(["code"])
            comment_col = find_col(["comment"]) or find_col(["notes"])
            group_number_col = find_col(["group", "number"]) or find_col(["group#"])
            category_col = find_col(["category"])
            agent_name_col = find_col(["agent", "name"]) or find_col(["agent"])
            work_date_col = find_col(["work", "date"])
            remark_col = find_col(["remark"])
            priority_status_col = find_col(["priority", "status"]) or find_col(
                ["priority"]
            )
            qc_agent_col = find_col(["qc", "agent"])
            qc_status_col = find_col(["qc", "status"])
            qc_comments_col = find_col(["qc", "comment"]) or find_col(["qc", "notes"])
            qc_date_col = find_col(["qc", "date"])

            # Find new columns
            plan_name_col = find_col(["plan", "name"])
            plan_number_col = find_col(["plan", "number"])
            supervisor_col = find_col(["supervisor"])
            shift_col = find_col(["shift"])
            auditor_col = find_col(["auditor"])
            agent1_col = find_col(["agent", "1"]) or find_col(["agent1"])
            remark1_col = find_col(["remark", "1"]) or find_col(["remark1"])

            # Find insurance columns
            primary_ins_col = find_col(["dental", "primary", "ins"]) or find_col(
                ["primary", "insurance"]
            )
            secondary_ins_col = find_col(["dental", "secondary", "ins"]) or find_col(
                ["secondary", "insurance"]
            )

            standardized = pd.DataFrame(index=df.index, columns=standard_columns)
            standardized["Office Name"] = df[office_col] if office_col else ""
            standardized["Provider"] = df[provider_col] if provider_col else ""
            standardized["Appointment Date"] = (
                df[appt_date_col] if appt_date_col else ""
            )
            # Convert Patient ID to string and strip whitespace for consistent comparison
            # Also remove .0 suffix from float values
            if patid_col:
                standardized["Patient ID"] = df[patid_col].astype(str).str.strip()
                # Remove .0 suffix from floating point numbers
                standardized["Patient ID"] = standardized["Patient ID"].str.replace(
                    r"\.0$", "", regex=True
                )
            else:
                standardized["Patient ID"] = ""

            if last_name_col or first_name_col:
                ln = df[last_name_col] if last_name_col else ""
                fn = df[first_name_col] if first_name_col else ""
                standardized["Patient Name"] = (
                    ln.fillna("").astype(str).str.strip()
                    + ", "
                    + fn.fillna("").astype(str).str.strip()
                )
                standardized["Patient Name"] = (
                    standardized["Patient Name"]
                    .str.strip(", ")
                    .replace(", $", "", regex=True)
                )
            else:
                standardized["Patient Name"] = ""
            standardized["Dental Primary Ins Carr"] = (
                df[primary_ins_col] if primary_ins_col else ""
            )
            standardized["Dental Secondary Ins Carr"] = (
                df[secondary_ins_col] if secondary_ins_col else ""
            )
            oon_20_col = find_col(["oon", "20"])
            standardized["OON 20%"] = df[oon_20_col] if oon_20_col else ""
            # Set "Received date" to current computer date in MM/DD/YYYY format
            current_date = datetime.now().strftime("%m/%d/%Y")
            standardized["Received date"] = current_date
            standardized["Source"] = df[source_col] if source_col else ""
            standardized["Status Code"] = df[status_code_col] if status_code_col else ""

            # Clean Comment column - remove special characters
            if comment_col:

                def clean_comment(text):
                    if pd.isna(text) or text == "":
                        return ""
                    text_str = str(text)
                    # Remove non-printable characters and keep only standard ASCII and common punctuation
                    import re

                    # Keep letters, numbers, spaces, and common punctuation
                    cleaned = re.sub(r"[^\x20-\x7E\n\r\t]", "", text_str)
                    return cleaned.strip()

                standardized["Comment"] = df[comment_col].apply(clean_comment)
            else:
                standardized["Comment"] = ""

            standardized["Plan Name"] = df[plan_name_col] if plan_name_col else ""
            standardized["Plan Number"] = df[plan_number_col] if plan_number_col else ""
            standardized["Group Number"] = (
                df[group_number_col] if group_number_col else ""
            )
            standardized["Category"] = df[category_col] if category_col else ""
            standardized["Agent Name"] = df[agent_name_col] if agent_name_col else ""
            standardized["Shift"] = df[shift_col] if shift_col else ""
            standardized["Supervisor"] = df[supervisor_col] if supervisor_col else ""
            standardized["Work Date"] = df[work_date_col] if work_date_col else ""
            standardized["Remark"] = df[remark_col] if remark_col else ""
            standardized["Priority Status"] = (
                df[priority_status_col] if priority_status_col else ""
            )
            standardized["Auditor"] = df[auditor_col] if auditor_col else ""
            standardized["QC Agent"] = df[qc_agent_col] if qc_agent_col else ""
            standardized["QC Status"] = df[qc_status_col] if qc_status_col else ""
            standardized["QC Comments"] = df[qc_comments_col] if qc_comments_col else ""
            standardized["QC Date"] = df[qc_date_col] if qc_date_col else ""
            standardized["Agent 1"] = df[agent1_col] if agent1_col else ""
            standardized["Remark 1"] = df[remark1_col] if remark1_col else ""

            # Find Eligibility column and set Remark based on its value
            eligibility_col = find_col(["eligibility"])

            # Create a temporary status column for filtering
            temp_status = pd.Series("", index=standardized.index)

            if eligibility_col:
                output_lines.append(f"   Found Eligibility column: '{eligibility_col}'")
                workable_count = 0
                completed_count = 0
                blank_eligibility_count = 0
                unrecognized_count = 0

                for idx in standardized.index:
                    eligibility_val = (
                        df.loc[idx, eligibility_col]
                        if eligibility_col and idx in df.index
                        else None
                    )

                    if pd.notna(eligibility_val):
                        eligibility_str = str(eligibility_val).strip()

                        # Check for X marks (✗, x, û - encoded version)
                        if (
                            "✗" in eligibility_str
                            or "x" in eligibility_str.lower()
                            or "û" in eligibility_str
                        ):
                            standardized.at[idx, "Remark"] = "Workable"
                            temp_status.at[idx] = "Workable"
                            workable_count += 1
                        # Check for check marks (✓, √, ü - encoded version)
                        elif (
                            "✓" in eligibility_str
                            or "√" in eligibility_str
                            or "ü" in eligibility_str
                            or "check" in eligibility_str.lower()
                        ):
                            temp_status.at[idx] = "Completed"
                            completed_count += 1
                        else:
                            # Unrecognized eligibility value
                            unrecognized_count += 1
                    else:
                        blank_eligibility_count += 1

                output_lines.append(
                    f"   ✅ Remark column populated: {workable_count} Workable, {completed_count} Completed, {blank_eligibility_count} Blank eligibility"
                )
            else:
                output_lines.append(
                    f"   ⚠️  Eligibility column not found - Remark column will be empty"
                )

            # Filter: Remove rows where temp_status is blank or "Completed" (keep only Workable)
            rows_before_filter = len(standardized)
            keep_mask = temp_status == "Workable"
            standardized = standardized[keep_mask]
            rows_removed = rows_before_filter - len(standardized)

            if rows_removed > 0:
                output_lines.append(
                    f"   🗑️  Removed {rows_removed} row(s) with blank or 'Completed' eligibility"
                )
                output_lines.append(
                    f"   ✅ Kept {len(standardized)} row(s) with 'Workable' in Remark"
                )

            # Ensure only the specified columns are included and in the correct order
            standardized = standardized[standard_columns]

            df = standardized

            # Report which source columns were mapped
            mapped_sources = []
            for label, src in [
                ("Office Name", office_col),
                ("Appointment Date", appt_date_col),
                ("Patient ID", patid_col),
                ("Patient Name", (last_name_col, first_name_col)),
                ("Dental Primary Ins Carr", primary_ins_col),
                ("Dental Secondary Ins Carr", secondary_ins_col),
                ("Received date", received_date_col),
                ("Source", source_col),
                ("Status Code", status_code_col),
                ("Comment", comment_col),
                ("Plan Name", plan_name_col),
                ("Group Number", group_number_col),
                ("Category", category_col),
                ("Agent Name", agent_name_col),
                ("Supervisor", supervisor_col),
                ("Work Date", work_date_col),
                ("Remark", remark_col),
                ("Priority Status", priority_status_col),
                ("Auditor", auditor_col),
                ("QC Agent", qc_agent_col),
                ("QC Status", qc_status_col),
                ("QC Comments", qc_comments_col),
                ("QC Date", qc_date_col),
                ("Agent 1", agent1_col),
                ("Remark 1", remark1_col),
            ]:
                if isinstance(src, tuple):
                    if any(s for s in src):
                        mapped_sources.append(label)
                elif src:
                    mapped_sources.append(label)
            output_lines.append(
                f"   ✅ Mapped {len(mapped_sources)}/{len(standard_columns)} column(s) from source data"
            )

            # Step 9: Show sample of standardized data
            output_lines.append("")
            sample_cols = df.columns.tolist()[:8]
            if sample_cols:
                sample_df = df[sample_cols].head(5)
                output_lines.append("   Sample (first 5 rows):")
                output_lines.append(sample_df.to_string(index=False))

            output_lines.append("")
            output_lines.append(
                f"   ✅ Final standardized shape: {df.shape[0]} rows × {df.shape[1]} columns"
            )
            output_lines.append(
                f"   Summary: Removed {blank_rows_removed + duplicate_headers_removed + summary_rows_removed} total unwanted rows"
            )
            output_lines.append("")

            processed_sheets[sheet_name] = df

        output_lines.append("=" * 70)
        output_lines.append("PROCESSING COMPLETE! FILE READY FOR DOWNLOAD")
        output_lines.append("=" * 70)

        smart_assist_data = processed_sheets
        smart_assist_filename = filename
        smart_assist_output = "\n".join(output_lines)

        total_rows = sum(len(df) for df in processed_sheets.values())
        sheets_count = len(processed_sheets)
        smart_assist_result = f"✅ Processing complete! Formatted {sheets_count} sheet(s) with {total_rows} total rows. All sections combined, blank rows removed, and headers consolidated."

        return _finish_smart_assist_upload()

    except Exception as e:
        import traceback

        error_details = traceback.format_exc()
        smart_assist_result = f"❌ Error processing file: {str(e)}"
        smart_assist_output = f"Error: {str(e)}\n\nDetails:\n{error_details}"
        return _finish_smart_assist_upload()


def _apply_imagen_openpyxl_worksheet(ws, column_headers):
    """Imagen-style sheet: green header #92d050 (bold, centered), thin borders on all cells, text format for date/time columns (rows 2+). Row 1 must already contain header values in column order."""
    if not column_headers:
        return
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ncols = len(column_headers)
    header_fill = PatternFill(
        start_color="92d050", end_color="92d050", fill_type="solid"
    )
    header_font = Font(bold=True)
    header_alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    for col_idx in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    max_row = ws.max_row or 1
    for row in range(1, max_row + 1):
        for col_idx in range(1, ncols + 1):
            ws.cell(row=row, column=col_idx).border = thin_border

    for idx, col in enumerate(column_headers, 1):
        col_lower = str(col).lower().strip().replace(" ", "").replace("_", "")
        if "date" not in col_lower and "time" not in col_lower:
            continue
        for row in range(2, max_row + 1):
            cell = ws.cell(row=row, column=idx)
            if cell.value:
                cell.number_format = "@"


def _apply_imagen_excel_sheet_styling(writer, sheet_name, df):
    """Imagen-style Excel export (pandas ExcelWriter): delegates to openpyxl worksheet styling."""
    if df is None or len(df.columns) == 0:
        return
    ws = writer.sheets[sheet_name]
    _apply_imagen_openpyxl_worksheet(ws, list(df.columns))


@app.route("/download_smart_assist", methods=["POST"])
def download_smart_assist():
    global smart_assist_data, smart_assist_filename, smart_assist_result, smart_assist_output

    if not smart_assist_data:
        return jsonify({"error": "No data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Smart Assist Report {date_str}.xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in smart_assist_data.items():
                    df_clean = df.copy()

                    # Format date columns
                    for col in df_clean.columns:
                        col_lower = (
                            col.lower().strip().replace(" ", "").replace("_", "")
                        )
                        if "date" in col_lower or "time" in col_lower:

                            def format_date(date_val):
                                if pd.isna(date_val) or date_val == "":
                                    return ""
                                try:
                                    if isinstance(date_val, pd.Timestamp):
                                        date_obj = date_val
                                    elif isinstance(date_val, str):
                                        date_obj = pd.to_datetime(
                                            date_val, errors="coerce"
                                        )
                                        if pd.isna(date_obj):
                                            return str(date_val)
                                    else:
                                        date_obj = pd.to_datetime(
                                            date_val, errors="coerce"
                                        )
                                        if pd.isna(date_obj):
                                            return str(date_val)
                                    return date_obj.strftime("%m/%d/%Y")
                                except (ValueError, TypeError, AttributeError):
                                    return str(date_val)

                            df_clean[col] = df_clean[col].apply(format_date)
                            df_clean[col] = df_clean[col].astype(str)

                    # Ensure Shift exists between Agent Name and Supervisor.
                    agent_name_col = None
                    supervisor_col = None
                    for col in df_clean.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if col_norm == "agent name":
                            agent_name_col = col
                        elif col_norm == "supervisor":
                            supervisor_col = col
                    if agent_name_col and supervisor_col:
                        shift_col = None
                        for col in df_clean.columns:
                            if str(col).strip().lower().replace("_", " ") == "shift":
                                shift_col = col
                                break

                        agent_idx = df_clean.columns.get_loc(agent_name_col)
                        target_idx = agent_idx + 1
                        if shift_col is None:
                            df_clean.insert(target_idx, "Shift", "")
                        else:
                            current_idx = df_clean.columns.get_loc(shift_col)
                            if current_idx != target_idx:
                                shift_data = df_clean[shift_col].copy()
                                if shift_col != "Shift":
                                    df_clean = df_clean.drop(columns=[shift_col])
                                else:
                                    df_clean = df_clean.drop(columns=["Shift"])
                                agent_idx = df_clean.columns.get_loc(agent_name_col)
                                target_idx = agent_idx + 1
                                df_clean.insert(target_idx, "Shift", shift_data)

                    # Ensure Team Leader column exists right after Supervisor.
                    supervisor_col = None
                    for col in df_clean.columns:
                        if str(col).strip().lower() == "supervisor":
                            supervisor_col = col
                            break
                    if supervisor_col:
                        team_leader_col = None
                        for col in df_clean.columns:
                            if str(col).strip().lower() == "team leader":
                                team_leader_col = col
                                break

                        supervisor_idx = df_clean.columns.get_loc(supervisor_col)
                        if team_leader_col is None:
                            df_clean.insert(supervisor_idx + 1, "Team Leader", "")
                        else:
                            # Keep existing data but move column right after Supervisor.
                            team_leader_data = df_clean[team_leader_col].copy()
                            if team_leader_col != "Team Leader":
                                df_clean = df_clean.drop(columns=[team_leader_col])
                            else:
                                df_clean = df_clean.drop(columns=["Team Leader"])
                            supervisor_idx = df_clean.columns.get_loc(supervisor_col)
                            df_clean.insert(
                                supervisor_idx + 1, "Team Leader", team_leader_data
                            )

                    # Ensure Relationship column exists between Group Number and Category.
                    group_number_col = None
                    category_col = None
                    for col in df_clean.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if col_norm == "group number":
                            group_number_col = col
                        elif col_norm == "category":
                            category_col = col
                    if group_number_col and category_col:
                        relationship_col = None
                        for col in df_clean.columns:
                            if str(col).strip().lower() == "relationship":
                                relationship_col = col
                                break

                        group_idx = df_clean.columns.get_loc(group_number_col)
                        category_idx = df_clean.columns.get_loc(category_col)
                        if relationship_col is None:
                            # Place right after Group Number (i.e., before Category in typical layout).
                            df_clean.insert(group_idx + 1, "Relationship", "")
                        else:
                            rel_idx = df_clean.columns.get_loc(relationship_col)
                            if rel_idx != group_idx + 1:
                                relationship_data = df_clean[relationship_col].copy()
                                if relationship_col != "Relationship":
                                    df_clean = df_clean.drop(columns=[relationship_col])
                                else:
                                    df_clean = df_clean.drop(columns=["Relationship"])
                                group_idx = df_clean.columns.get_loc(group_number_col)
                                df_clean.insert(
                                    group_idx + 1, "Relationship", relationship_data
                                )

                    df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df_clean)

            smart_assist_data = None
            smart_assist_filename = None
            smart_assist_result = None
            smart_assist_output = ""

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_smart_assist", methods=["POST"])
def reset_smart_assist():
    global smart_assist_data, smart_assist_filename, smart_assist_result, smart_assist_output

    try:
        smart_assist_data = None
        smart_assist_filename = None
        smart_assist_result = "🔄 Smart assist report formatting tool reset successfully! All files and data have been cleared."
        smart_assist_output = ""

        return redirect("/comparison?tab=smartassist")

    except Exception as e:
        smart_assist_result = (
            f"❌ Error resetting smart assist report formatting tool: {str(e)}"
        )
        return redirect("/comparison?tab=smartassist")


def _airpay_format_date_mmddyyyy(date_val):
    """Format a value as MM/DD/YYYY when parseable; otherwise return original string."""
    if pd.isna(date_val) or date_val == "":
        return ""
    try:
        if isinstance(date_val, pd.Timestamp):
            date_obj = date_val
        else:
            date_obj = pd.to_datetime(date_val, errors="coerce")
            if pd.isna(date_obj):
                return str(date_val)
        return date_obj.strftime("%m/%d/%Y")
    except (ValueError, TypeError, AttributeError):
        return str(date_val)


def _airpay_has_insurance_value(val):
    """True when insurance cell has a usable non-empty value."""
    if pd.isna(val):
        return False
    s = str(val).strip()
    return bool(s) and s.lower() not in ("nan", "none", "nat")


def _airpay_step2_add_payer_columns(df):
    """
    Add (PMS) Payer and Insurance Type from Dental Primary/Secondary Ins Carr.
    Primary → PRIMARY; Secondary → SECONDARY. If both have values, emit two rows.
    """
    if df is None or df.empty:
        out = df.copy() if df is not None else pd.DataFrame()
        if "(PMS) Payer" not in out.columns:
            out["(PMS) Payer"] = ""
        if "Insurance Type" not in out.columns:
            out["Insurance Type"] = ""
        return out

    primary_col = None
    secondary_col = None
    for col in df.columns:
        key = str(col).strip().lower()
        if key == "dental primary ins carr":
            primary_col = col
        elif key == "dental secondary ins carr":
            secondary_col = col

    # Drop existing target columns if re-processing
    work = df.copy()
    for drop_col in ("(PMS) Payer", "Insurance Type"):
        if drop_col in work.columns:
            work = work.drop(columns=[drop_col])

    out_rows = []
    for _, row in work.iterrows():
        primary_val = row[primary_col] if primary_col is not None else None
        secondary_val = row[secondary_col] if secondary_col is not None else None
        has_primary = _airpay_has_insurance_value(primary_val)
        has_secondary = _airpay_has_insurance_value(secondary_val)

        if has_primary:
            r = row.copy()
            r["(PMS) Payer"] = str(primary_val).strip()
            r["Insurance Type"] = "PRIMARY"
            out_rows.append(r)
        if has_secondary:
            r = row.copy()
            r["(PMS) Payer"] = str(secondary_val).strip()
            r["Insurance Type"] = "SECONDARY"
            out_rows.append(r)
        if not has_primary and not has_secondary:
            r = row.copy()
            r["(PMS) Payer"] = ""
            r["Insurance Type"] = ""
            out_rows.append(r)

    if not out_rows:
        work["(PMS) Payer"] = ""
        work["Insurance Type"] = ""
        return work

    result = pd.DataFrame(out_rows).reset_index(drop=True)

    # Place new columns after Dental Secondary Ins Carr (or Primary, or at end)
    cols = [c for c in result.columns if c not in ("(PMS) Payer", "Insurance Type")]
    insert_after = None
    if secondary_col is not None and secondary_col in cols:
        insert_after = secondary_col
    elif primary_col is not None and primary_col in cols:
        insert_after = primary_col
    if insert_after is not None:
        idx = cols.index(insert_after) + 1
        cols = cols[:idx] + ["(PMS) Payer", "Insurance Type"] + cols[idx:]
    else:
        cols = cols + ["(PMS) Payer", "Insurance Type"]
    return result[cols]


AIRPAY_COMBINED_FILL_COLUMNS = [
    "Dental Primary Ins Carr",
    "Dental Secondary Ins Carr",
    "(PMS) Payer",
    "Insurance Type",
]


def _airpay_normalize_patient_id(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    if s.endswith(".0"):
        core = s[:-2]
        if core.replace("-", "", 1).isdigit():
            s = core
    return s.lower()


def _airpay_find_named_col(df, target_name):
    target = str(target_name).strip().lower()
    for col in df.columns:
        if str(col).strip().lower() == target:
            return col
    return None


def _airpay_build_combined_output(step4_data, step2_data):
    """
    Step 4 skeleton: fill insurance columns from Step 2 when
    (PMS) Patient ID matches. Unmatched fill columns are blank.
    First Step 2 row for a Patient ID wins if duplicates exist.
    """
    lookup = {}
    if step2_data:
        for _, src_df in step2_data.items():
            if src_df is None or src_df.empty:
                continue
            pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
            if pid_col is None:
                continue
            src_cols = {}
            for fill_col in AIRPAY_COMBINED_FILL_COLUMNS:
                found = _airpay_find_named_col(src_df, fill_col)
                if found is not None:
                    src_cols[fill_col] = found
            for _, row in src_df.iterrows():
                pid = _airpay_normalize_patient_id(row.get(pid_col))
                if not pid or pid in lookup:
                    continue
                values = {}
                for fill_col in AIRPAY_COMBINED_FILL_COLUMNS:
                    src_name = src_cols.get(fill_col)
                    val = row.get(src_name) if src_name is not None else ""
                    if pd.isna(val):
                        val = ""
                    values[fill_col] = val
                lookup[pid] = values

    combined = {}
    matched = 0
    unmatched = 0
    for sheet_name, base_df in (step4_data or {}).items():
        out = base_df.copy(deep=True) if base_df is not None else pd.DataFrame()
        for fill_col in AIRPAY_COMBINED_FILL_COLUMNS:
            if fill_col not in out.columns:
                out[fill_col] = ""

        if out.empty:
            combined[sheet_name] = out
            continue

        pid_col = _airpay_find_named_col(out, "(PMS) Patient ID")
        fill_values = {col: [] for col in AIRPAY_COMBINED_FILL_COLUMNS}

        for _, row in out.iterrows():
            pid = (
                _airpay_normalize_patient_id(row.get(pid_col)) if pid_col is not None else ""
            )
            values = lookup.get(pid) if pid else None
            if values:
                matched += 1
                for fill_col in AIRPAY_COMBINED_FILL_COLUMNS:
                    fill_values[fill_col].append(values.get(fill_col, ""))
            else:
                unmatched += 1
                for fill_col in AIRPAY_COMBINED_FILL_COLUMNS:
                    fill_values[fill_col].append("")

        for fill_col in AIRPAY_COMBINED_FILL_COLUMNS:
            out[fill_col] = fill_values[fill_col]
        combined[sheet_name] = out

    return combined, matched, unmatched


def _airpay_gc_patient_id_key(val):
    """Same Patient ID key rules as General Comparison."""
    if isinstance(val, pd.Series):
        val = val.iloc[0] if len(val) > 0 else ""
    try:
        if pd.isna(val):
            return ""
    except (ValueError, TypeError):
        pass
    normalized = normalize_patient_id(val)
    if normalized is None:
        return ""
    return str(normalized).strip()


def _airpay_update_step1_remarks_from_step4(step1_data, step4_data):
    """
    General Comparison: primary = Step 1, main = Step 4.
    Key = (PMS) Patient ID. Update Remark on Step 1 from Step 4 matches.

    Returns two sheets for the Eligible download:
      - "Updated Remark": Step 1 rows matched to Step 4 (Remark filled)
      - "Blank Remark": Step 1 rows with no Step 4 match (Remark blank)
    """
    PREFERRED_REMARKS = {"UPDATED", "QCP", "ASST"}
    remark_by_key = {}
    remark_priority_by_key = {}

    if step4_data:
        for _, src_df in step4_data.items():
            if src_df is None or src_df.empty:
                continue
            pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
            remark_col = _airpay_find_named_col(src_df, "Remark")
            if pid_col is None or remark_col is None:
                continue
            for _, row in src_df.iterrows():
                key = _airpay_gc_patient_id_key(row.get(pid_col))
                if not key:
                    continue
                remark_val = row.get(remark_col)
                if pd.isna(remark_val):
                    remark_val = ""
                remark_str = str(remark_val).strip()
                prefer = remark_str.upper() in PREFERRED_REMARKS
                if key not in remark_by_key or prefer:
                    remark_by_key[key] = remark_val
                    remark_priority_by_key[key] = prefer
                elif not remark_priority_by_key.get(key):
                    # last non-empty-key occurrence wins when no preferred remark yet
                    remark_by_key[key] = remark_val

    updated_rows = []
    blank_rows = []
    columns = None
    matched = 0
    unmatched = 0
    for _, base_df in (step1_data or {}).items():
        out = base_df.copy(deep=True) if base_df is not None else pd.DataFrame()
        if out.empty:
            continue
        if columns is None:
            columns = list(out.columns)
        remark_col = _airpay_find_named_col(out, "Remark")
        if remark_col is None:
            out["Remark"] = ""
            remark_col = "Remark"
            if columns is not None and "Remark" not in columns:
                columns = list(out.columns)
        pid_col = _airpay_find_named_col(out, "(PMS) Patient ID")
        if pid_col is None:
            blank_rows.append(out)
            unmatched += len(out)
            continue

        match_idx = []
        blank_idx = []
        new_remarks = {}
        out = out.reset_index(drop=True)
        for i, row in out.iterrows():
            key = _airpay_gc_patient_id_key(row.get(pid_col))
            if key and key in remark_by_key:
                match_idx.append(i)
                new_remarks[i] = remark_by_key[key]
                matched += 1
            else:
                blank_idx.append(i)
                unmatched += 1

        if match_idx:
            matched_df = out.iloc[match_idx].copy()
            matched_df[remark_col] = [new_remarks[i] for i in match_idx]
            updated_rows.append(matched_df)
        if blank_idx:
            blank_df = out.iloc[blank_idx].copy()
            blank_df[remark_col] = ""
            blank_rows.append(blank_df)

    if columns is None:
        columns = []
    updated_df = (
        pd.concat(updated_rows, ignore_index=True, sort=False)
        if updated_rows
        else pd.DataFrame(columns=columns)
    )
    blank_df = (
        pd.concat(blank_rows, ignore_index=True, sort=False)
        if blank_rows
        else pd.DataFrame(columns=columns)
    )
    return (
        {"Updated Remark": updated_df, "Blank Remark": blank_df},
        matched,
        unmatched,
    )


def _airpay_merge_blank_remark_from_step3(eligible_sheets, step3_data):
    """
    General Comparison Pass 2: primary = Blank Remark sheet, main = Step 3.
    Key = (PMS) Patient ID. Only Step 3 rows with Remark == "Conversion" are used.
    Matched rows get Remark = Conversion, move Blank Remark → Updated Remark.
    Unmatched Blank Remark rows stay as-is.
    Returns (updated_eligible_sheets, matched_count, still_blank_count).
    """
    remark_by_key = {}

    if step3_data:
        for _, src_df in step3_data.items():
            if src_df is None or src_df.empty:
                continue
            pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
            remark_col = _airpay_find_named_col(src_df, "Remark")
            if pid_col is None or remark_col is None:
                continue
            for _, row in src_df.iterrows():
                remark_val = row.get(remark_col)
                remark_str = (
                    str(remark_val).strip() if pd.notna(remark_val) else ""
                )
                if remark_str.lower() != "conversion":
                    continue
                key = _airpay_gc_patient_id_key(row.get(pid_col))
                if not key:
                    continue
                remark_by_key[key] = "Conversion"

    updated_df = (eligible_sheets or {}).get("Updated Remark")
    blank_df = (eligible_sheets or {}).get("Blank Remark")
    if updated_df is None:
        updated_df = pd.DataFrame()
    else:
        updated_df = updated_df.copy(deep=True)
    if blank_df is None or blank_df.empty:
        return (
            {
                "Updated Remark": updated_df,
                "Blank Remark": (
                    blank_df.copy(deep=True)
                    if blank_df is not None
                    else pd.DataFrame()
                ),
            },
            0,
            0 if blank_df is None else len(blank_df),
        )

    blank_df = blank_df.copy(deep=True).reset_index(drop=True)
    remark_col = _airpay_find_named_col(blank_df, "Remark")
    if remark_col is None:
        blank_df["Remark"] = ""
        remark_col = "Remark"
    pid_col = _airpay_find_named_col(blank_df, "(PMS) Patient ID")
    if pid_col is None or not remark_by_key:
        return (
            {"Updated Remark": updated_df, "Blank Remark": blank_df},
            0,
            len(blank_df),
        )

    match_idx = []
    stay_idx = []
    new_remarks = {}
    for i, row in blank_df.iterrows():
        key = _airpay_gc_patient_id_key(row.get(pid_col))
        if key and key in remark_by_key:
            match_idx.append(i)
            new_remarks[i] = remark_by_key[key]
        else:
            stay_idx.append(i)

    if match_idx:
        moved = blank_df.iloc[match_idx].copy()
        moved[remark_col] = [new_remarks[i] for i in match_idx]
        if updated_df is None or updated_df.empty:
            updated_df = moved.reset_index(drop=True)
        else:
            moved_aligned = moved.reindex(columns=list(updated_df.columns))
            updated_df = pd.concat(
                [updated_df, moved_aligned], ignore_index=True
            )

    remaining_blank = (
        blank_df.iloc[stay_idx].reset_index(drop=True)
        if stay_idx
        else blank_df.iloc[0:0].copy()
    )
    return (
        {"Updated Remark": updated_df, "Blank Remark": remaining_blank},
        len(match_idx),
        len(stay_idx),
    )


def _airpay_append_step4_missing_from_updated_remark(eligible_sheets, step4_data):
    """
    Pass 3: For each Step 4 (PMS) Patient ID not already on Updated Remark,
    append that Step 4 row to Updated Remark. IDs present on both keep the
    existing Updated Remark row only (Step 4 row skipped).
    On appended rows, Location is filled from Step 4 Office Name.
    Blank Remark unchanged.
    Returns (updated_eligible_sheets, appended_count).
    """
    updated_df = (eligible_sheets or {}).get("Updated Remark")
    blank_df = (eligible_sheets or {}).get("Blank Remark")
    if updated_df is None:
        updated_df = pd.DataFrame()
    else:
        updated_df = updated_df.copy(deep=True)
    if blank_df is None:
        blank_df = pd.DataFrame()
    else:
        blank_df = blank_df.copy(deep=True)

    existing_keys = set()
    updated_pid_col = _airpay_find_named_col(updated_df, "(PMS) Patient ID")
    if updated_pid_col is not None and not updated_df.empty:
        for _, row in updated_df.iterrows():
            key = _airpay_gc_patient_id_key(row.get(updated_pid_col))
            if key:
                existing_keys.add(key)

    to_append = []
    for _, src_df in (step4_data or {}).items():
        if src_df is None or src_df.empty:
            continue
        pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
        if pid_col is None:
            continue
        src = src_df.reset_index(drop=True)
        for _, row in src.iterrows():
            key = _airpay_gc_patient_id_key(row.get(pid_col))
            if not key or key in existing_keys:
                continue
            to_append.append(row)
            existing_keys.add(key)

    appended = len(to_append)
    if appended:
        extra = pd.DataFrame(to_append)
        # Pass 3: Location ← Office Name (from Step 4 Smart Assist Report)
        office_col = _airpay_find_named_col(extra, "Office Name")
        if office_col is not None:
            loc_col = _airpay_find_named_col(extra, "Location")
            office_vals = extra[office_col].apply(
                lambda v: "" if pd.isna(v) else str(v).strip()
            )
            if loc_col is not None:
                extra[loc_col] = office_vals
            else:
                extra["Location"] = office_vals
        if updated_df.empty:
            updated_df = extra.reset_index(drop=True)
        else:
            if (
                _airpay_find_named_col(updated_df, "Location") is None
                and "Location" in extra.columns
            ):
                updated_df["Location"] = ""
            extra_aligned = extra.reindex(columns=list(updated_df.columns))
            updated_df = pd.concat(
                [updated_df, extra_aligned], ignore_index=True
            )

    return (
        {"Updated Remark": updated_df, "Blank Remark": blank_df},
        appended,
    )


def _airpay_append_step3_conversion_missing_from_updated_remark(
    eligible_sheets, step3_data
):
    """
    Pass 4 (after Step 4 append): For each Step 3 row with Remark == Conversion
    whose (PMS) Patient ID is not already on Updated Remark, append that Step 3
    row. IDs present on both keep Updated Remark only (Step 3 row skipped).
    On appended rows, Location is filled from Step 3 Office Name.
    Blank Remark unchanged.
    Returns (updated_eligible_sheets, appended_count).
    """
    updated_df = (eligible_sheets or {}).get("Updated Remark")
    blank_df = (eligible_sheets or {}).get("Blank Remark")
    if updated_df is None:
        updated_df = pd.DataFrame()
    else:
        updated_df = updated_df.copy(deep=True)
    if blank_df is None:
        blank_df = pd.DataFrame()
    else:
        blank_df = blank_df.copy(deep=True)

    existing_keys = set()
    updated_pid_col = _airpay_find_named_col(updated_df, "(PMS) Patient ID")
    if updated_pid_col is not None and not updated_df.empty:
        for _, row in updated_df.iterrows():
            key = _airpay_gc_patient_id_key(row.get(updated_pid_col))
            if key:
                existing_keys.add(key)

    to_append = []
    for _, src_df in (step3_data or {}).items():
        if src_df is None or src_df.empty:
            continue
        pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
        remark_col = _airpay_find_named_col(src_df, "Remark")
        if pid_col is None or remark_col is None:
            continue
        src = src_df.reset_index(drop=True)
        for _, row in src.iterrows():
            remark_val = row.get(remark_col)
            remark_str = (
                str(remark_val).strip() if pd.notna(remark_val) else ""
            )
            if remark_str.lower() != "conversion":
                continue
            key = _airpay_gc_patient_id_key(row.get(pid_col))
            if not key or key in existing_keys:
                continue
            to_append.append(row)
            existing_keys.add(key)

    appended = len(to_append)
    if appended:
        extra = pd.DataFrame(to_append)
        # Pass 4: Location ← Office Name (from Step 3 Conversion Report)
        office_col = _airpay_find_named_col(extra, "Office Name")
        if office_col is not None:
            loc_col = _airpay_find_named_col(extra, "Location")
            office_vals = extra[office_col].apply(
                lambda v: "" if pd.isna(v) else str(v).strip()
            )
            if loc_col is not None:
                extra[loc_col] = office_vals
            else:
                extra["Location"] = office_vals
        if updated_df.empty:
            updated_df = extra.reset_index(drop=True)
        else:
            # Ensure Location exists on target so filled values survive reindex
            if (
                _airpay_find_named_col(updated_df, "Location") is None
                and "Location" in extra.columns
            ):
                updated_df["Location"] = ""
            extra_aligned = extra.reindex(columns=list(updated_df.columns))
            # If Location exists on both but Office Name was dropped by reindex,
            # prefer values already copied onto Location above.
            updated_df = pd.concat(
                [updated_df, extra_aligned], ignore_index=True
            )

    return (
        {"Updated Remark": updated_df, "Blank Remark": blank_df},
        appended,
    )


def _airpay_step3_primary_ins_by_patient_id(step3_data):
    """
    Map (PMS) Patient ID → Dental Primary Ins Carr from Conversion Report (Step 3).
    First non-empty Dental Primary Ins Carr wins per Patient ID.
    """
    lookup = {}
    for _, src_df in (step3_data or {}).items():
        if src_df is None or src_df.empty:
            continue
        pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
        ins_col = _airpay_find_named_col(src_df, "Dental Primary Ins Carr")
        if pid_col is None or ins_col is None:
            continue
        for _, row in src_df.iterrows():
            key = _airpay_gc_patient_id_key(row.get(pid_col))
            if not key or key in lookup:
                continue
            ins_val = row.get(ins_col)
            if pd.isna(ins_val):
                continue
            ins_str = str(ins_val).strip()
            if not ins_str or ins_str.lower() == "nan":
                continue
            lookup[key] = ins_str
    return lookup


def _airpay_step2_provider_name_by_patient_id(step2_data):
    """
    Map (PMS) Patient ID → Provider Name from Appointment Report (Step 2).
    Accepts Provider Name or Provider. First non-empty wins per Patient ID.
    """
    lookup = {}
    for _, src_df in (step2_data or {}).items():
        if src_df is None or src_df.empty:
            continue
        pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
        provider_col = _airpay_find_named_col(src_df, "Provider Name")
        if provider_col is None:
            provider_col = _airpay_find_named_col(src_df, "Provider")
        if pid_col is None or provider_col is None:
            continue
        for _, row in src_df.iterrows():
            key = _airpay_gc_patient_id_key(row.get(pid_col))
            if not key or key in lookup:
                continue
            val = row.get(provider_col)
            if pd.isna(val):
                continue
            val_str = str(val).strip()
            if not val_str or val_str.lower() == "nan":
                continue
            lookup[key] = val_str
    return lookup


def _airpay_step2_office_name_by_patient_id(step2_data):
    """
    Map (PMS) Patient ID → Office Name from Appointment Report (Step 2).
    First non-empty wins per Patient ID.
    """
    lookup = {}
    for _, src_df in (step2_data or {}).items():
        if src_df is None or src_df.empty:
            continue
        pid_col = _airpay_find_named_col(src_df, "(PMS) Patient ID")
        office_col = _airpay_find_named_col(src_df, "Office Name")
        if pid_col is None or office_col is None:
            continue
        for _, row in src_df.iterrows():
            key = _airpay_gc_patient_id_key(row.get(pid_col))
            if not key or key in lookup:
                continue
            val = row.get(office_col)
            if pd.isna(val):
                continue
            val_str = str(val).strip()
            if not val_str or val_str.lower() == "nan":
                continue
            lookup[key] = val_str
    return lookup


def _airpay_format_eligible_final_sheets(
    sheets_data, step3_data=None, step2_data=None
):
    """
    Final Eligible output shaping for each sheet:
      - Merge Subscriber Last Name + Subscriber First Name → Subscriber Name
        as "Last, First"; drop the source columns
      - Drop Patient Last Name and Patient First Name
      - Reorder to AIRPAY_ELIGIBLE_OUTPUT_COLUMNS; missing cols added blank;
        drop any columns after Remark 1 (no extras kept)
      - (PMS) Payer starting with "CONVERSION DEFAULT" → Dental Primary Ins Carr
        from Conversion Report (by Patient ID); else "No Insurance"
      - Apply format_insurance_name() to (PMS) Payer (same rules as Insurance Formatting)
      - Blank (PMS) Payer → "No Insurance"; any case of "no insurance" → "No Insurance"
      - Blank Status + Remark == Workable → Status = "From SA Report"
      - Blank Status + Remark == Conversion → Status = "From Conv Report"
      - Then set all Remark values to "Workable" on every sheet
      - Blank Provider Name ← Appointment Report (Step 2) by Patient ID (first wins)
      - Location ← Appointment Report Office Name when present (else keep existing)
      - Allocation Date and Received Date filled with today's date (MM/DD/YYYY)
      - Move Updated Remark rows with (PMS) Payer == "No Insurance" onto
        a "No Insurance" sheet (removed from Updated Remark)
      - Move rows whose (PMS) Payer is in AIRPAY_NOT_TO_WORK_PAYERS onto
        "Insurance Not to Work" (removed from other sheets)
      - Move rows whose Location is in AIRPAY_NOT_TO_WORK_LOCATIONS onto
        "Location Not to Work" (removed from ALL other sheets)
      - Dedupe Updated Remark only by Insurance Type + (PMS) Payer +
        (PMS) Patient ID; keep first occurrence, move later duplicates to
        "Duplicates" (other sheets are left unchanged)
      - On Updated Remark only: if Location is in AIRPAY_OON_20_YES_LOCATIONS,
        set OON 20% = "YES"
    """

    def _cell_str(val):
        if pd.isna(val):
            return ""
        s = str(val).strip()
        return "" if s.lower() == "nan" else s

    def _normalize_payer(val):
        s = _cell_str(val)
        if not s or s.lower() == "no insurance":
            return "No Insurance"
        return val if pd.notna(val) else "No Insurance"

    def _format_payer(val):
        s = _cell_str(val)
        if not s:
            return "No Insurance"
        formatted = format_insurance_name(s)
        if pd.isna(formatted):
            return "No Insurance"
        out = _cell_str(formatted)
        return out if out else "No Insurance"

    def _combine_last_first(last, first):
        if last and first:
            return f"{last}, {first}"
        return last or first

    primary_ins_by_pid = _airpay_step3_primary_ins_by_patient_id(step3_data)
    provider_by_pid = _airpay_step2_provider_name_by_patient_id(step2_data)
    office_by_pid = _airpay_step2_office_name_by_patient_id(step2_data)
    today_mmddyyyy = datetime.now().strftime("%m/%d/%Y")

    formatted = {}
    for sheet_name, base_df in (sheets_data or {}).items():
        df = base_df.copy(deep=True) if base_df is not None else pd.DataFrame()

        sub_last = _airpay_find_named_col(df, "Subscriber Last Name")
        sub_first = _airpay_find_named_col(df, "Subscriber First Name")
        if not df.empty and (sub_last is not None or sub_first is not None):
            subscriber_name = [
                _combine_last_first(
                    _cell_str(row[sub_last]) if sub_last else "",
                    _cell_str(row[sub_first]) if sub_first else "",
                )
                for _, row in df.iterrows()
            ]
            drop_sub = [c for c in (sub_last, sub_first) if c is not None]
            df = df.drop(columns=drop_sub)
            if "Subscriber Name" in df.columns:
                df = df.drop(columns=["Subscriber Name"])
            df["Subscriber Name"] = subscriber_name
        elif _airpay_find_named_col(df, "Subscriber Name") is None:
            df["Subscriber Name"] = "" if len(df) else pd.Series(dtype=object)

        drop_patient = []
        for name in ("Patient Last Name", "Patient First Name"):
            col = _airpay_find_named_col(df, name)
            if col is not None:
                drop_patient.append(col)
        if drop_patient:
            df = df.drop(columns=drop_patient)

        # Map existing columns → canonical preferred names (case-insensitive)
        rename_map = {}
        used_src = set()
        for preferred in AIRPAY_ELIGIBLE_OUTPUT_COLUMNS:
            src = _airpay_find_named_col(df, preferred)
            if src is not None and src not in used_src:
                if src != preferred:
                    rename_map[src] = preferred
                used_src.add(src)
        if rename_map:
            df = df.rename(columns=rename_map)

        # Allocation Date + Received Date: today's date MM/DD/YYYY
        for date_col_name in ("Allocation Date", "Received Date"):
            existing = _airpay_find_named_col(df, date_col_name)
            if existing is not None and existing != date_col_name:
                df = df.rename(columns={existing: date_col_name})
            df[date_col_name] = today_mmddyyyy if len(df) else ""

        ordered = []
        for preferred in AIRPAY_ELIGIBLE_OUTPUT_COLUMNS:
            if preferred in df.columns:
                ordered.append(preferred)
            else:
                df[preferred] = ""
                ordered.append(preferred)

        # Keep only preferred columns through Remark 1; drop everything after
        df = df[ordered]

        payer_col = _airpay_find_named_col(df, "(PMS) Payer")
        pid_col = _airpay_find_named_col(df, "(PMS) Patient ID")
        if payer_col is not None and not df.empty:
            # CONVERSION DEFAULT… → Dental Primary Ins Carr from Step 3 (or No Insurance)
            new_payers = []
            for _, row in df.iterrows():
                payer_s = _cell_str(row.get(payer_col))
                if payer_s.lower().startswith("conversion default"):
                    key = (
                        _airpay_gc_patient_id_key(row.get(pid_col))
                        if pid_col is not None
                        else ""
                    )
                    ins = primary_ins_by_pid.get(key, "") if key else ""
                    new_payers.append(ins if ins else "No Insurance")
                else:
                    new_payers.append(row.get(payer_col))
            df[payer_col] = new_payers
            # Same insurance-name rules as Insurance Formatting tab
            df[payer_col] = df[payer_col].apply(_format_payer)
            # Blank / any-case "no insurance" → "No Insurance"
            df[payer_col] = df[payer_col].apply(_normalize_payer)

        # Blank Status + Remark Workable/Conversion → From SA / Conv Report
        status_col = _airpay_find_named_col(df, "Status")
        remark_col = _airpay_find_named_col(df, "Remark")
        if status_col is not None and remark_col is not None and not df.empty:
            new_status = []
            for _, row in df.iterrows():
                status_s = _cell_str(row.get(status_col))
                remark_s = _cell_str(row.get(remark_col)).lower()
                if not status_s and remark_s == "workable":
                    new_status.append("From SA Report")
                elif not status_s and remark_s == "conversion":
                    new_status.append("From Conv Report")
                else:
                    new_status.append(row.get(status_col))
            df[status_col] = new_status

        # All Remark values → Workable (after Status rules that depend on Remark)
        if remark_col is not None:
            df[remark_col] = "Workable"
        else:
            df["Remark"] = "Workable"

        # Blank Provider Name ← Step 2 Appointment Report (first non-empty per PID)
        provider_col = _airpay_find_named_col(df, "Provider Name")
        pid_col_for_provider = _airpay_find_named_col(df, "(PMS) Patient ID")
        if (
            provider_col is not None
            and pid_col_for_provider is not None
            and not df.empty
            and provider_by_pid
        ):
            new_providers = []
            for _, row in df.iterrows():
                current = _cell_str(row.get(provider_col))
                if current:
                    new_providers.append(row.get(provider_col))
                    continue
                key = _airpay_gc_patient_id_key(row.get(pid_col_for_provider))
                new_providers.append(
                    provider_by_pid.get(key, "") if key else ""
                )
            df[provider_col] = new_providers

        # Location ← Step 2 Office Name when present; else keep existing Location
        loc_col = _airpay_find_named_col(df, "Location")
        pid_col_for_loc = _airpay_find_named_col(df, "(PMS) Patient ID")
        if (
            loc_col is not None
            and pid_col_for_loc is not None
            and not df.empty
            and office_by_pid
        ):
            new_locations = []
            for _, row in df.iterrows():
                key = _airpay_gc_patient_id_key(row.get(pid_col_for_loc))
                office_val = office_by_pid.get(key, "") if key else ""
                if office_val:
                    new_locations.append(office_val)
                else:
                    new_locations.append(row.get(loc_col))
            df[loc_col] = new_locations

        formatted[sheet_name] = df

    # Move No Insurance payer rows from Updated Remark → No Insurance sheet
    updated_df = formatted.get("Updated Remark")
    if updated_df is None:
        updated_df = pd.DataFrame()
    else:
        updated_df = updated_df.copy(deep=True)

    columns = (
        list(updated_df.columns)
        if updated_df is not None and not updated_df.empty
        else list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS)
    )
    payer_col = _airpay_find_named_col(updated_df, "(PMS) Payer")
    if payer_col is not None and not updated_df.empty:
        no_ins_mask = updated_df[payer_col].apply(
            lambda v: str(v).strip().lower() == "no insurance"
            if pd.notna(v)
            else False
        )
        no_ins_df = updated_df.loc[no_ins_mask].reset_index(drop=True)
        kept_df = updated_df.loc[~no_ins_mask].reset_index(drop=True)
    else:
        no_ins_df = pd.DataFrame(columns=columns)
        kept_df = updated_df

    formatted["Updated Remark"] = kept_df
    formatted["No Insurance"] = no_ins_df

    # Move listed (PMS) Payer values from all sheets → Insurance Not to Work
    ins_ntw_parts = []
    for sheet_name in list(formatted.keys()):
        if sheet_name == "Insurance Not to Work":
            continue
        df = formatted[sheet_name]
        if df is None or df.empty:
            continue
        payer_col_ntw = _airpay_find_named_col(df, "(PMS) Payer")
        if payer_col_ntw is None:
            continue

        def _is_not_to_work_payer(v, _cell=_cell_str):
            return _cell(v).lower() in AIRPAY_NOT_TO_WORK_PAYERS

        mask = df[payer_col_ntw].apply(_is_not_to_work_payer)
        if mask.any():
            ins_ntw_parts.append(df.loc[mask].copy())
            formatted[sheet_name] = df.loc[~mask].reset_index(drop=True)

    if ins_ntw_parts:
        ins_ntw_df = pd.concat(ins_ntw_parts, ignore_index=True, sort=False)
        ins_ntw_df = ins_ntw_df.reindex(columns=list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS))
    else:
        ins_ntw_df = pd.DataFrame(columns=list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS))
    formatted["Insurance Not to Work"] = ins_ntw_df

    def _row_is_blocked_location(row, loc_col, office_col):
        """True if Location or Office Name matches a not-to-work location."""
        keys = AIRPAY_NOT_TO_WORK_LOCATION_KEYS
        if loc_col is not None:
            if _airpay_location_match_key(row.get(loc_col)) in keys:
                return True
        if office_col is not None:
            if _airpay_location_match_key(row.get(office_col)) in keys:
                return True
        return False

    def _pull_blocked_locations_into_ntw(formatted_map, existing_ntw=None):
        """
        Remove blocked-location rows from every sheet except Location Not to Work
        (especially Updated Remark) and collect them onto Location Not to Work.
        """
        parts = []
        if existing_ntw is not None and not existing_ntw.empty:
            parts.append(existing_ntw.copy())

        for sheet_name in list(formatted_map.keys()):
            if sheet_name == "Location Not to Work":
                continue
            df = formatted_map[sheet_name]
            if df is None or df.empty:
                continue
            loc_col = _airpay_find_named_col(df, "Location")
            office_col = _airpay_find_named_col(df, "Office Name")
            if loc_col is None and office_col is None:
                continue

            mask = df.apply(
                lambda row: _row_is_blocked_location(row, loc_col, office_col),
                axis=1,
            )
            if mask.any():
                parts.append(df.loc[mask].copy())
                formatted_map[sheet_name] = df.loc[~mask].reset_index(drop=True)

        if parts:
            ntw = pd.concat(parts, ignore_index=True, sort=False)
            ntw = ntw.reindex(columns=list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS))
        else:
            ntw = pd.DataFrame(columns=list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS))
        formatted_map["Location Not to Work"] = ntw
        return formatted_map

    # Location Not to Work — pull listed locations off every other sheet
    # (Updated Remark, Blank Remark, No Insurance, Insurance Not to Work, …)
    formatted = _pull_blocked_locations_into_ntw(formatted)

    # Duplicates — Updated Remark ONLY
    # Key: Insurance Type + (PMS) Payer + (PMS) Patient ID
    # Keep first occurrence; move later matches to Duplicates.
    # Blank Remark / No Insurance / Location Not to Work / Insurance Not to Work
    # are not deduped.
    seen_keys = set()
    dup_parts = []
    df = formatted.get("Updated Remark")
    if df is not None and not df.empty:
        ins_type_col = _airpay_find_named_col(df, "Insurance Type")
        payer_dup_col = _airpay_find_named_col(df, "(PMS) Payer")
        pid_dup_col = _airpay_find_named_col(df, "(PMS) Patient ID")
        if pid_dup_col is not None:
            keep_idx = []
            dup_idx = []
            df = df.reset_index(drop=True)
            for i, row in df.iterrows():
                pid_s = _airpay_gc_patient_id_key(row.get(pid_dup_col))
                if not pid_s:
                    # No Patient ID → cannot apply duplicate formula; keep row
                    keep_idx.append(i)
                    continue
                ins_s = (
                    _cell_str(row.get(ins_type_col)).lower()
                    if ins_type_col
                    else ""
                )
                payer_s = (
                    _cell_str(row.get(payer_dup_col)).lower()
                    if payer_dup_col
                    else ""
                )
                key = f"{ins_s}|{payer_s}|{pid_s}"
                if key in seen_keys:
                    dup_idx.append(i)
                else:
                    seen_keys.add(key)
                    keep_idx.append(i)

            if dup_idx:
                dup_parts.append(df.iloc[dup_idx].copy())
            formatted["Updated Remark"] = (
                df.iloc[keep_idx].reset_index(drop=True)
                if keep_idx
                else df.iloc[0:0].copy()
            )

    if dup_parts:
        dup_df = pd.concat(dup_parts, ignore_index=True, sort=False)
        dup_df = dup_df.reindex(columns=list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS))
    else:
        dup_df = pd.DataFrame(columns=list(AIRPAY_ELIGIBLE_OUTPUT_COLUMNS))
    formatted["Duplicates"] = dup_df

    # FINAL sweep: blocked locations must not remain on Updated Remark (or any
    # other sheet) — including any that landed on Duplicates. Location wins.
    formatted = _pull_blocked_locations_into_ntw(
        formatted, existing_ntw=formatted.get("Location Not to Work")
    )

    # Updated Remark only: listed Locations → OON 20% = YES
    updated_for_oon = formatted.get("Updated Remark")
    if updated_for_oon is not None and not updated_for_oon.empty:
        updated_for_oon = updated_for_oon.copy(deep=True)
        loc_col_oon = _airpay_find_named_col(updated_for_oon, "Location")
        oon_col = _airpay_find_named_col(updated_for_oon, "OON 20%")
        if oon_col is None:
            updated_for_oon["OON 20%"] = ""
            oon_col = "OON 20%"
        if loc_col_oon is not None:
            new_oon = []
            for _, row in updated_for_oon.iterrows():
                if (
                    _airpay_location_match_key(row.get(loc_col_oon))
                    in AIRPAY_OON_20_YES_LOCATION_KEYS
                ):
                    new_oon.append("YES")
                else:
                    new_oon.append(row.get(oon_col))
            updated_for_oon[oon_col] = new_oon
        # Keep preferred column order
        for preferred in AIRPAY_ELIGIBLE_OUTPUT_COLUMNS:
            if preferred not in updated_for_oon.columns:
                updated_for_oon[preferred] = ""
        updated_for_oon = updated_for_oon[
            [c for c in AIRPAY_ELIGIBLE_OUTPUT_COLUMNS if c in updated_for_oon.columns]
        ]
        formatted["Updated Remark"] = updated_for_oon

    # Stable sheet order for download
    ordered_sheets = {}
    for name in (
        "Updated Remark",
        "Blank Remark",
        "No Insurance",
        "Location Not to Work",
        "Insurance Not to Work",
        "Duplicates",
    ):
        if name in formatted:
            ordered_sheets[name] = formatted[name]
    for name, df in formatted.items():
        if name not in ordered_sheets:
            ordered_sheets[name] = df
    return ordered_sheets


def _airpay_send_excel_download(sheets_dict, filename, conversion_style=False):
    """Write sheets to an in-memory xlsx with Imagen styling and return as attachment."""
    from io import BytesIO

    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df in sheets_dict.items():
            df_clean = df.copy()
            if conversion_style and "Conversion" in df_clean.columns:
                df_clean = df_clean.drop(columns=["Conversion"])

            for col in df_clean.columns:
                col_lower = str(col).lower().strip().replace(" ", "").replace("_", "")
                if conversion_style:
                    if col_lower not in ("apptdate", "appointmentdate"):
                        continue
                elif "date" not in col_lower and "time" not in col_lower:
                    continue
                df_clean[col] = df_clean[col].apply(_airpay_format_date_mmddyyyy)
                if not conversion_style:
                    df_clean[col] = df_clean[col].astype(str)

            safe_sheet = str(sheet_name)[:31] or "Sheet1"
            df_clean.to_excel(writer, sheet_name=safe_sheet, index=False)
            _apply_imagen_excel_sheet_styling(writer, safe_sheet, df_clean)

    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _airpay_post_labeled_file(endpoint, file_storage, extra_form=None):
    """POST a labeled upload to an existing formatter endpoint (reuses its logic)."""
    from io import BytesIO

    file_storage.seek(0)
    raw = file_storage.read()
    fname = secure_filename(file_storage.filename) or "upload.bin"
    data = {"file": (BytesIO(raw), fname)}
    if extra_form:
        data.update(extra_form)
    with app.test_client() as client:
        return client.post(
            endpoint, data=data, content_type="multipart/form-data"
        )


@app.route("/upload_airpay_all", methods=["POST"])
def upload_airpay_all():
    """Process AirPay steps 1–4 + combine Day/Night Shift (step 5) in one request."""
    global airpay_result
    global airpay_step1_data, airpay_step1_filename, airpay_step1_result
    global airpay_step2_data, airpay_step2_filename, airpay_step2_result
    global airpay_step3_data, airpay_step3_filename, airpay_step3_result
    global airpay_step4_data, airpay_step4_filename, airpay_step4_result
    global airpay_eligible_data
    global airpay_step5_day_filename, airpay_step5_night_filename
    global airpay_step5_data, airpay_step5_result
    global airpay_step6_data, airpay_step6_filename, airpay_step6_result
    global airpay_before_allocation_data, airpay_before_allocation_result

    airpay_file = request.files.get("airpay_file")
    appointment_file = request.files.get("appointment_file")
    conversion_file = request.files.get("conversion_file")
    smart_assist_file = request.files.get("smart_assist_file")
    day_shift_file = request.files.get("day_shift_file")
    night_shift_file = request.files.get("night_shift_file")
    iv_file = request.files.get("iv_file")

    missing = []
    if not airpay_file or not airpay_file.filename:
        missing.append("AirPay Appointments CSV")
    if not appointment_file or not appointment_file.filename:
        missing.append("Appointment Report")
    if not conversion_file or not conversion_file.filename:
        missing.append("Conversion Report")
    if not smart_assist_file or not smart_assist_file.filename:
        missing.append("Smart Assist Report")
    if not day_shift_file or not day_shift_file.filename:
        missing.append("Day Shift Consolidated")
    if not night_shift_file or not night_shift_file.filename:
        missing.append("Night Shift Consolidated")
    if not iv_file or not iv_file.filename:
        missing.append("IV Consolidate")
    if missing:
        airpay_result = "❌ Please select all files: " + ", ".join(missing)
        return redirect("/comparison?tab=airpay")

    # Clear previous outputs
    airpay_step1_data = None
    airpay_step1_filename = None
    airpay_step1_result = None
    airpay_step2_data = None
    airpay_step2_filename = None
    airpay_step2_result = None
    airpay_step3_data = None
    airpay_step3_filename = None
    airpay_step3_result = None
    airpay_step4_data = None
    airpay_step4_filename = None
    airpay_step4_result = None
    airpay_eligible_data = None
    airpay_step5_day_filename = None
    airpay_step5_night_filename = None
    airpay_step5_data = None
    airpay_step5_result = None
    airpay_step6_data = None
    airpay_step6_filename = None
    airpay_step6_result = None
    airpay_before_allocation_data = None
    airpay_before_allocation_result = None

    try:
        # 5) Day + Night Shift Consolidated combine (runs with Process All)
        ok5, msg5 = _airpay_run_step5_combine(day_shift_file, night_shift_file)
        if not ok5:
            airpay_result = "❌ Day/Night Shift combine failed. " + msg5
            return redirect("/comparison?tab=airpay")

        # 6) IV Consolidate — load and keep for download
        ok6, msg6 = _airpay_run_step6_iv(iv_file)
        if not ok6:
            airpay_result = "❌ IV Consolidate failed. " + msg6
            return redirect("/comparison?tab=airpay")

        # 1) AirPay CSV (labeled slot → /upload_airpay_step1)
        _airpay_post_labeled_file("/upload_airpay_step1", airpay_file)
        if (
            not airpay_step1_data
            or not airpay_step1_result
            or "error" in str(airpay_step1_result).lower()
        ):
            airpay_result = (
                "❌ AirPay Appointments failed. "
                + (airpay_step1_result or "Unknown error")
            )
            return redirect("/comparison?tab=airpay")

        # 2) Appointment Report
        _airpay_post_labeled_file(
            "/upload_appointment_report",
            appointment_file,
            {"from_airpay": "1"},
        )
        if (
            not airpay_step2_data
            or not airpay_step2_result
            or "error" in str(airpay_step2_result).lower()
        ):
            airpay_result = (
                "❌ Appointment Report failed. "
                + (airpay_step2_result or "Unknown error")
            )
            return redirect("/comparison?tab=airpay")

        # 3) Conversion Report
        _airpay_post_labeled_file(
            "/upload_conversion",
            conversion_file,
            {"from_airpay": "1"},
        )
        if (
            not airpay_step3_data
            or not airpay_step3_result
            or "error" in str(airpay_step3_result).lower()
        ):
            airpay_result = (
                "❌ Conversion Report failed. "
                + (airpay_step3_result or "Unknown error")
            )
            return redirect("/comparison?tab=airpay")

        # 4) Smart Assist Report
        _airpay_post_labeled_file(
            "/upload_smart_assist",
            smart_assist_file,
            {"from_airpay": "1"},
        )
        if (
            not airpay_step4_data
            or not airpay_step4_result
            or "error" in str(airpay_step4_result).lower()
            or "processing complete" not in str(airpay_step4_result).lower()
        ):
            airpay_result = (
                "❌ Smart Assist Report failed. "
                + (airpay_step4_result or "Unknown error")
            )
            return redirect("/comparison?tab=airpay")

        combined, matched, unmatched = _airpay_build_combined_output(
            airpay_step4_data, airpay_step2_data
        )
        airpay_step4_data = combined
        # Pass 1: GC Step1 × Step4 → Updated Remark / Blank Remark
        eligible, remark_matched, remark_unmatched = (
            _airpay_update_step1_remarks_from_step4(
                airpay_step1_data, airpay_step4_data
            )
        )
        # Pass 2: GC Blank Remark × Step3 → matches append to Updated Remark
        eligible, step3_matched, still_blank = (
            _airpay_merge_blank_remark_from_step3(eligible, airpay_step3_data)
        )
        # Pass 3: append Step 4 rows missing from Updated Remark (no duplicates)
        eligible, step4_appended = (
            _airpay_append_step4_missing_from_updated_remark(
                eligible, airpay_step4_data
            )
        )
        # Pass 4: append Step 3 Conversion rows missing from Updated Remark
        eligible, step3_appended = (
            _airpay_append_step3_conversion_missing_from_updated_remark(
                eligible, airpay_step3_data
            )
        )
        # Final Eligible shaping: Subscriber Name + drop Patient First/Last Name
        airpay_eligible_data = _airpay_format_eligible_final_sheets(
            eligible, airpay_step3_data, airpay_step2_data
        )

        # Before Allocation: GC Eligible (primary) × File No. 6 IV Consolidate
        ok_ba, msg_ba = _airpay_run_before_allocation()
        if not ok_ba:
            airpay_result = "❌ Before Allocation failed. " + msg_ba
            return redirect("/comparison?tab=airpay")

        airpay_result = (
            "✅ Process All completed successfully! "
            f"Step 5 Day/Night combine: {msg5} "
            f"Step 6 IV Consolidate: {msg6} "
            f"Before Allocation: {msg_ba} "
            f"Step 4 Smart Assist insurance columns filled from Step 2 on (PMS) Patient ID "
            f"({matched} matched row(s), {unmatched} unmatched row(s) with insurance columns blanked). "
            f"Eligible: Pass 1 Step1×Step4 "
            f"({remark_matched} Updated Remark, {remark_unmatched} Blank Remark); "
            f"Pass 2 Blank Remark×Step3 Conversion "
            f"({step3_matched} moved to Updated Remark, {still_blank} remain Blank Remark); "
            f"Pass 3 Step 4 missing from Updated Remark "
            f"({step4_appended} Step 4 row(s) appended); "
            f"Pass 4 Step 3 Conversion missing from Updated Remark "
            f"({step3_appended} Step 3 row(s) appended). "
            "Download each output below."
        )
        return redirect("/comparison?tab=airpay")

    except Exception as e:
        airpay_result = f"❌ Error processing AirPay files: {str(e)}"
        return redirect("/comparison?tab=airpay")


@app.route("/upload_airpay_step1", methods=["POST"])
def upload_airpay_step1():
    """Step 1: AirPay appointments CSV → blank Remark + MM/DD/YYYY Appointment Date → Excel."""
    global airpay_step1_data, airpay_step1_filename, airpay_step1_result
    global airpay_step2_data, airpay_step2_filename, airpay_step2_result
    global airpay_step3_data, airpay_step3_filename, airpay_step3_result
    global airpay_step4_data, airpay_step4_filename, airpay_step4_result

    if "file" not in request.files:
        airpay_step1_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=airpay")

    file = request.files["file"]
    if file.filename == "":
        airpay_step1_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=airpay")

    try:
        filename = secure_filename(file.filename)
        if not filename.lower().endswith(".csv"):
            airpay_step1_result = "❌ Error: Please upload a CSV file (.csv)"
            return redirect("/comparison?tab=airpay")

        file.seek(0)
        try:
            df = pd.read_csv(file)
        except Exception:
            file.seek(0)
            df = pd.read_csv(file, encoding="latin-1")

        # Format Appointment Date column (flexible name match)
        appt_date_col = None
        for col in df.columns:
            col_norm = str(col).lower().strip().replace(" ", "").replace("_", "")
            if col_norm in ("appointmentdate", "apptdate") or (
                "appointment" in col_norm and "date" in col_norm
            ):
                appt_date_col = col
                break
        if appt_date_col is None:
            for col in df.columns:
                col_norm = str(col).lower().strip().replace(" ", "").replace("_", "")
                if col_norm == "date" or col_norm.endswith("date"):
                    appt_date_col = col
                    break

        if appt_date_col is not None:
            df[appt_date_col] = df[appt_date_col].apply(_airpay_format_date_mmddyyyy)
            df[appt_date_col] = df[appt_date_col].astype(str)

        # Location: "<prefix>: <location_name>" → keep location_name only in Location
        location_col = None
        for col in df.columns:
            if str(col).lower().strip().replace(" ", "").replace("_", "") == "location":
                location_col = col
                break

        def _extract_location_name(val):
            if pd.isna(val) or val == "":
                return ""
            s = str(val).strip()
            if ":" in s:
                return s.split(":", 1)[1].strip()
            return s

        location_cleaned = False
        if location_col is not None:
            df[location_col] = df[location_col].apply(_extract_location_name)
            location_cleaned = True
        # Drop Provider Name if present in source (not needed for AirPay Step 1)
        if "Provider Name" in df.columns:
            df = df.drop(columns=["Provider Name"])

        # Rename Patient ID → (PMS) Patient ID (if present)
        pms_patient_id_col = None
        for col in list(df.columns):
            col_key = str(col).strip().lower()
            if col_key in ("(pms) patient id", "pms patient id"):
                pms_patient_id_col = col
                break
            if col_key == "patient id":
                df = df.rename(columns={col: "(PMS) Patient ID"})
                pms_patient_id_col = "(PMS) Patient ID"
                break

        # Combine Patient Last Name + Patient First Name → Patient Name ("Last, First")
        last_name_col = None
        first_name_col = None
        for col in df.columns:
            col_key = str(col).strip().lower()
            if col_key == "patient last name":
                last_name_col = col
            elif col_key == "patient first name":
                first_name_col = col

        patient_name_added = False
        if last_name_col is not None or first_name_col is not None:

            def _combine_patient_name(row):
                last = (
                    str(row[last_name_col]).strip()
                    if last_name_col and pd.notna(row[last_name_col])
                    else ""
                )
                if last.lower() == "nan":
                    last = ""
                first = (
                    str(row[first_name_col]).strip()
                    if first_name_col and pd.notna(row[first_name_col])
                    else ""
                )
                if first.lower() == "nan":
                    first = ""
                if last and first:
                    return f"{last}, {first}"
                return last or first

            patient_name_values = df.apply(_combine_patient_name, axis=1)
            if "Patient Name" in df.columns:
                df = df.drop(columns=["Patient Name"])

            # Place Patient Name beside (PMS) Patient ID
            if pms_patient_id_col is not None and pms_patient_id_col in df.columns:
                insert_at = list(df.columns).index(pms_patient_id_col) + 1
                df.insert(insert_at, "Patient Name", patient_name_values)
            else:
                df["Patient Name"] = patient_name_values
            patient_name_added = True

        # Blank Remark column (add if missing)
        remark_col = None
        for col in df.columns:
            if str(col).lower().strip() == "remark":
                remark_col = col
                break
        if remark_col is None:
            df["Remark"] = ""
        else:
            df[remark_col] = ""

        extras = ["Blank Remark column added"]
        if appt_date_col:
            extras.append("Appointment Date formatted as MM/DD/YYYY")
        if location_cleaned:
            extras.append("Location cleaned to value after ':'")
        elif location_col is None:
            extras.append("Location column not found")
        if patient_name_added:
            extras.append(
                "Patient Name created from Patient Last Name + Patient First Name"
            )
        if pms_patient_id_col:
            extras.append("Patient ID renamed to (PMS) Patient ID")

        airpay_step1_data = {"AirPay Appointments": df}
        airpay_step1_filename = filename
        airpay_step1_result = (
            f"✅ Step 1 complete! Processed {len(df)} row(s) from {filename}. "
            + "; ".join(extras)
            + "."
        )

        # Re-running step 1 clears later steps
        airpay_step2_data = None
        airpay_step2_filename = None
        airpay_step2_result = None
        airpay_step3_data = None
        airpay_step3_filename = None
        airpay_step3_result = None
        airpay_step4_data = None
        airpay_step4_filename = None
        airpay_step4_result = None

        return redirect("/comparison?tab=airpay")

    except Exception as e:
        airpay_step1_data = None
        airpay_step1_filename = None
        airpay_step1_result = f"❌ Error processing AirPay CSV: {str(e)}"
        return redirect("/comparison?tab=airpay")


@app.route("/download_airpay_step1", methods=["POST"])
def download_airpay_step1():
    global airpay_step1_data
    if not airpay_step1_data:
        return jsonify({"error": "No Step 1 data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"AirPay Appointments {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    try:
        return _airpay_send_excel_download(airpay_step1_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_airpay_step2", methods=["POST"])
def download_airpay_step2():
    global airpay_step2_data
    if not airpay_step2_data:
        return jsonify({"error": "No Step 2 data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"Appointment Report {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    try:
        return _airpay_send_excel_download(airpay_step2_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_airpay_step3", methods=["POST"])
def download_airpay_step3():
    global airpay_step3_data
    if not airpay_step3_data:
        return jsonify({"error": "No Step 3 data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"Conversion Report {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    try:
        return _airpay_send_excel_download(
            airpay_step3_data, filename, conversion_style=True
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_airpay_step4", methods=["POST"])
def download_airpay_step4():
    global airpay_step4_data
    if not airpay_step4_data:
        return jsonify({"error": "No Step 4 data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"Smart Assist Report {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    try:
        return _airpay_send_excel_download(airpay_step4_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_airpay_eligible", methods=["POST"])
def download_airpay_eligible():
    global airpay_eligible_data
    if not airpay_eligible_data:
        return jsonify({"error": "No Eligible AirPay appointments to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = (
            f"Eligible AirPay appointments {datetime.now().strftime('%m_%d_%Y')}.xlsx"
        )
    try:
        return _airpay_send_excel_download(airpay_eligible_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


def _airpay_flatten_workbook_sheets(sheets_dict, shift_label):
    """
    Flatten all sheets from one workbook into a single DataFrame.
    Ensures a Shift column tagged with shift_label (Day/Night).
    """
    frames = []
    for sheet_name, df in (sheets_dict or {}).items():
        if df is None or df.empty:
            continue
        part = df.copy(deep=True)
        part["_Source Sheet"] = str(sheet_name)
        frames.append(part)
    if not frames:
        out = pd.DataFrame()
    else:
        out = pd.concat(frames, ignore_index=True, sort=False)

    # Ensure Shift column exists and fill blanks with Day/Night label
    shift_col = None
    for col in out.columns:
        if str(col).strip().lower().replace("_", " ") == "shift":
            shift_col = col
            break
    if shift_col is None:
        out["Shift"] = shift_label
    else:
        if shift_col != "Shift":
            out = out.rename(columns={shift_col: "Shift"})
        filled = []
        for v in out["Shift"]:
            if pd.isna(v) or str(v).strip() == "" or str(v).strip().lower() == "nan":
                filled.append(shift_label)
            else:
                filled.append(v)
        out["Shift"] = filled
    return out


def _airpay_run_step5_combine(day_file, night_file):
    """
    Combine Day + Night Shift Consolidated uploads into airpay_step5_data.
    Returns (ok: bool, message: str).
    """
    global airpay_step5_day_filename, airpay_step5_night_filename
    global airpay_step5_data, airpay_step5_result

    try:
        day_name = secure_filename(day_file.filename)
        night_name = secure_filename(night_file.filename)
        day_file.seek(0)
        night_file.seek(0)
        day_sheets = pd.read_excel(day_file, sheet_name=None, engine="openpyxl")
        night_sheets = pd.read_excel(night_file, sheet_name=None, engine="openpyxl")

        day_df = _airpay_flatten_workbook_sheets(day_sheets, "Day")
        night_df = _airpay_flatten_workbook_sheets(night_sheets, "Night")

        if day_df.empty and night_df.empty:
            airpay_step5_data = None
            airpay_step5_result = "❌ Both Day/Night files have no data rows to combine."
            return False, airpay_step5_result

        combined = pd.concat([day_df, night_df], ignore_index=True, sort=False)
        if "_Source Sheet" in combined.columns:
            combined = combined.drop(columns=["_Source Sheet"])

        airpay_step5_day_filename = day_name
        airpay_step5_night_filename = night_name
        airpay_step5_data = {"Combined": combined}
        airpay_step5_result = (
            f"✅ Day ({day_name}): {len(day_df)} row(s); "
            f"Night ({night_name}): {len(night_df)} row(s); "
            f"Combined total: {len(combined)} row(s). "
            f"Shift tagged Day/Night."
        )
        return True, airpay_step5_result
    except Exception as e:
        airpay_step5_data = None
        airpay_step5_result = f"❌ Error combining Day/Night Shift files: {str(e)}"
        return False, airpay_step5_result


def _airpay_run_step6_iv(iv_file):
    """Load IV Consolidate workbook into airpay_step6_data. Returns (ok, message)."""
    global airpay_step6_data, airpay_step6_filename, airpay_step6_result

    try:
        filename = secure_filename(iv_file.filename)
        iv_file.seek(0)
        sheets = pd.read_excel(iv_file, sheet_name=None, engine="openpyxl")
        if not sheets:
            airpay_step6_data = None
            airpay_step6_filename = None
            airpay_step6_result = "❌ IV Consolidate file has no sheets."
            return False, airpay_step6_result

        total_rows = sum(
            len(df) for df in sheets.values() if df is not None and not df.empty
        )
        airpay_step6_data = {
            name: df.copy(deep=True) for name, df in sheets.items()
        }
        airpay_step6_filename = filename
        airpay_step6_result = (
            f"✅ Loaded {len(sheets)} sheet(s), {total_rows} total row(s)."
        )
        return True, airpay_step6_result
    except Exception as e:
        airpay_step6_data = None
        airpay_step6_filename = None
        airpay_step6_result = f"❌ Error loading IV Consolidate: {str(e)}"
        return False, airpay_step6_result


def _airpay_flatten_sheets_dict(sheets_dict):
    """Stack all non-empty sheets from a workbook dict into one DataFrame."""
    frames = []
    for _, df in (sheets_dict or {}).items():
        if df is None or df.empty:
            continue
        part = df.copy(deep=True)
        part.columns = [str(c).strip() for c in part.columns]
        frames.append(part)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True, sort=False)


def _airpay_align_gc_columns(primary_df, main_df, requested_names, role_label):
    """
    Resolve requested column names on both frames (case-insensitive).
    Rename main columns to primary's actual names so GC keys align.
    Returns (key_or_update_cols_on_primary, main_df_renamed, error_or_None).
    """
    rename_main = {}
    resolved_primary = []
    missing_primary = []
    missing_main = []
    for name in requested_names:
        p_col = _airpay_find_named_col(primary_df, name)
        m_col = _airpay_find_named_col(main_df, name)
        if p_col is None:
            missing_primary.append(name)
        if m_col is None:
            missing_main.append(name)
        if p_col is not None and m_col is not None:
            resolved_primary.append(p_col)
            if m_col != p_col:
                rename_main[m_col] = p_col
    if missing_primary:
        return (
            None,
            main_df,
            f"{role_label} column(s) missing in primary (Eligible AirPay Appointments): "
            + ", ".join(missing_primary),
        )
    if missing_main:
        return (
            None,
            main_df,
            f"{role_label} column(s) missing in Consolidate (File No. 6): "
            + ", ".join(missing_main),
        )
    if rename_main:
        main_df = main_df.rename(columns=rename_main)
    return resolved_primary, main_df, None


def _airpay_set_remark_for_payers(
    df, payer_keys, new_remark, skip_remark_keys=None
):
    """
    When (PMS) Payer matches payer_keys (case-insensitive strip), set Remark.
    Skips rows whose current Remark is in skip_remark_keys (case-insensitive).
    Returns (df, rows_updated).
    """
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame(), 0

    out = df.copy(deep=True)
    out.columns = [str(c).strip() for c in out.columns]
    payer_col = _airpay_find_named_col(out, "(PMS) Payer")
    remark_col = _airpay_find_named_col(out, "Remark")
    if payer_col is None:
        return out, 0
    if remark_col is None:
        out["Remark"] = ""
        remark_col = "Remark"

    skip_keys = skip_remark_keys or set()
    updated = 0
    for idx in out.index:
        payer_val = out.at[idx, payer_col]
        if pd.isna(payer_val):
            continue
        payer_key = str(payer_val).strip().lower()
        if not payer_key or payer_key not in payer_keys:
            continue
        remark_val = out.at[idx, remark_col]
        remark_key = (
            ""
            if pd.isna(remark_val) or str(remark_val).strip() == ""
            else str(remark_val).strip().lower()
        )
        if remark_key in skip_keys:
            continue
        out.at[idx, remark_col] = new_remark
        updated += 1
    return out, updated


def _airpay_set_need_to_allocate_for_ntbp(df):
    """
    When Remark is NTBP (case-insensitive), set Agent Name to "Need to Allocate".
    Ensures Agent Name column exists. Returns (df, rows_updated).
    """
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame(), 0

    out = df.copy(deep=True)
    out.columns = [str(c).strip() for c in out.columns]
    remark_col = _airpay_find_named_col(out, "Remark")
    if remark_col is None:
        return out, 0

    agent_col = _airpay_find_named_col(out, "Agent Name")
    if agent_col is None:
        out["Agent Name"] = ""
        agent_col = "Agent Name"

    updated = 0
    for idx in out.index:
        remark_val = out.at[idx, remark_col]
        if pd.isna(remark_val) or str(remark_val).strip().lower() != "ntbp":
            continue
        out.at[idx, agent_col] = "Need to Allocate"
        updated += 1
    return out, updated


def _airpay_transfer_agent_name_to_agent1(df):
    """
    For rows with a non-blank Agent Name:
      - copy Agent Name → Agent 1, then clear Agent Name
      - copy Remark → Remark 1
    Ensures Agent 1 / Remark 1 columns exist. Returns (df, rows_transferred).
    """
    if df is None or df.empty:
        return df if df is not None else pd.DataFrame(), 0

    out = df.copy(deep=True)
    out.columns = [str(c).strip() for c in out.columns]

    agent_col = _airpay_find_named_col(out, "Agent Name")
    if agent_col is None:
        return out, 0

    remark_col = _airpay_find_named_col(out, "Remark")
    agent1_col = _airpay_find_named_col(out, "Agent 1")
    if agent1_col is None:
        out["Agent 1"] = ""
        agent1_col = "Agent 1"
    remark1_col = _airpay_find_named_col(out, "Remark 1")
    if remark1_col is None:
        out["Remark 1"] = ""
        remark1_col = "Remark 1"

    transferred = 0
    for idx in out.index:
        agent_val = out.at[idx, agent_col]
        if pd.isna(agent_val) or str(agent_val).strip() == "":
            continue
        agent_str = str(agent_val).strip()
        out.at[idx, agent1_col] = agent_str
        out.at[idx, agent_col] = ""
        if remark_col is not None:
            remark_val = out.at[idx, remark_col]
            if pd.isna(remark_val) or str(remark_val).strip() == "":
                out.at[idx, remark1_col] = ""
            else:
                out.at[idx, remark1_col] = str(remark_val).strip()
        transferred += 1
    return out, transferred


def _airpay_gc_pass(primary_df, main_df, pass_label):
    """
    One General Comparison pass with Before Allocation keys/update columns.
    Returns (updated_df, matched, updated_cells, error_or_None).
    """
    primary_df = primary_df.copy(deep=True)
    main_df = main_df.copy(deep=True)
    primary_df.columns = [str(c).strip() for c in primary_df.columns]
    main_df.columns = [str(c).strip() for c in main_df.columns]

    if primary_df.empty:
        return None, 0, 0, f"{pass_label}: primary data is empty."
    if main_df.empty:
        return None, 0, 0, f"{pass_label}: secondary/main data is empty."

    key_cols, main_df, err = _airpay_align_gc_columns(
        primary_df,
        main_df,
        AIRPAY_BEFORE_ALLOCATION_KEY_COLUMNS,
        "Key",
    )
    if err:
        return None, 0, 0, f"{pass_label}: {err}"

    update_cols, main_df, err = _airpay_align_gc_columns(
        primary_df,
        main_df,
        AIRPAY_BEFORE_ALLOCATION_UPDATE_COLUMNS,
        "Update",
    )
    if err:
        return None, 0, 0, f"{pass_label}: {err}"

    updated_df, matched, updated_cells, gc_err = _general_comparison_apply_updates(
        primary_df, main_df, key_cols, update_cols
    )
    if gc_err:
        return None, 0, 0, f"{pass_label}: {gc_err}"
    return updated_df, matched, updated_cells, None


def _airpay_run_before_allocation():
    """
    Before Allocation (Step 8) — two General Comparison passes, same keys/columns:
      Pass 1: primary = Eligible "Updated Remark", main = IV Consolidate (File 6)
      Pass 2: primary = Pass 1 result, main = Day/Night Shift Combined (Output 5)
    Final output replaces Step 8 as "Before Allocation".
    Returns (ok: bool, message: str).
    """
    global airpay_eligible_data, airpay_step5_data, airpay_step6_data
    global airpay_before_allocation_data, airpay_before_allocation_result

    try:
        if not airpay_eligible_data:
            airpay_before_allocation_data = None
            airpay_before_allocation_result = (
                "❌ Before Allocation requires Eligible AirPay Appointments."
            )
            return False, airpay_before_allocation_result
        if not airpay_step6_data:
            airpay_before_allocation_data = None
            airpay_before_allocation_result = (
                "❌ Before Allocation requires File No. 6 (IV Consolidate)."
            )
            return False, airpay_before_allocation_result
        if not airpay_step5_data:
            airpay_before_allocation_data = None
            airpay_before_allocation_result = (
                "❌ Before Allocation requires Day / Night Shift Combined (Output 5)."
            )
            return False, airpay_before_allocation_result

        # Pass 1 primary: Updated Remark sheet only
        primary_df = None
        for name, df in airpay_eligible_data.items():
            if str(name).strip().lower() == "updated remark":
                primary_df = (
                    df.copy(deep=True) if df is not None else pd.DataFrame()
                )
                break
        if primary_df is None:
            airpay_before_allocation_data = None
            available = ", ".join(str(n) for n in airpay_eligible_data.keys())
            airpay_before_allocation_result = (
                "❌ Before Allocation requires Eligible sheet 'Updated Remark'. "
                f"Available sheets: {available or '(none)'}"
            )
            return False, airpay_before_allocation_result

        iv_main = _airpay_flatten_sheets_dict(airpay_step6_data)
        pass1_df, m1, c1, err1 = _airpay_gc_pass(
            primary_df,
            iv_main,
            "Pass 1 (Updated Remark × IV Consolidate)",
        )
        if err1:
            airpay_before_allocation_data = None
            airpay_before_allocation_result = f"❌ {err1}"
            return False, airpay_before_allocation_result

        # Pass 2 secondary: Day / Night Shift Combined
        if "Combined" in airpay_step5_data:
            day_night_main = airpay_step5_data["Combined"].copy(deep=True)
        else:
            first_name = next(iter(airpay_step5_data.keys()))
            day_night_main = airpay_step5_data[first_name].copy(deep=True)

        pass2_df, m2, c2, err2 = _airpay_gc_pass(
            pass1_df,
            day_night_main,
            "Pass 2 (Before Allocation × Day/Night Combined)",
        )
        if err2:
            airpay_before_allocation_data = None
            airpay_before_allocation_result = f"❌ {err2}"
            return False, airpay_before_allocation_result

        # Split GC-updated Updated Remark: Today = allowed remarks; AV = the rest
        remark_col = _airpay_find_named_col(pass2_df, "Remark")
        if remark_col is None:
            today_df = pass2_df.iloc[0:0].copy()
            av_df = pass2_df.copy(deep=True).reset_index(drop=True)
        else:
            remark_norm = pass2_df[remark_col].map(
                lambda v: (
                    ""
                    if (pd.isna(v) or str(v).strip() == "")
                    else str(v).strip().lower()
                )
            )
            today_mask = remark_norm.isin(AIRPAY_BEFORE_ALLOCATION_TODAY_REMARKS)
            today_df = pass2_df.loc[today_mask].copy(deep=True).reset_index(drop=True)
            av_df = pass2_df.loc[~today_mask].copy(deep=True).reset_index(drop=True)

        # Agent Name → Agent 1 (clear Agent Name); Remark → Remark 1 when copied
        today_df, today_xfer = _airpay_transfer_agent_name_to_agent1(today_df)
        av_df, av_xfer = _airpay_transfer_agent_name_to_agent1(av_df)

        # Today only: listed (PMS) Payer values → Remark = "NTC"
        today_df, ntc_payer_rows = _airpay_set_remark_for_payers(
            today_df, AIRPAY_BEFORE_ALLOCATION_NTC_PAYERS, "NTC"
        )
        # Today only: FAX payers → Remark = "FAX" (do not overwrite NTC/NTBP)
        today_df, fax_payer_rows = _airpay_set_remark_for_payers(
            today_df,
            AIRPAY_BEFORE_ALLOCATION_FAX_PAYERS,
            "FAX",
            skip_remark_keys=AIRPAY_BEFORE_ALLOCATION_FAX_SKIP_REMARKS,
        )
        # Today only: Skygen payers → Remark = "Skygen"
        today_df, skygen_payer_rows = _airpay_set_remark_for_payers(
            today_df, AIRPAY_BEFORE_ALLOCATION_SKYGEN_PAYERS, "Skygen"
        )

        # Remark NTBP → Agent Name = "Need to Allocate" on Today only
        today_df, ntbp_today = _airpay_set_need_to_allocate_for_ntbp(today_df)

        # Step 8 workbook: Eligible sheets; Updated Remark → Today/AV split
        out_workbook = {}
        for name, df in airpay_eligible_data.items():
            if str(name).strip().lower() == "updated remark":
                out_workbook["Today"] = today_df
            elif df is None:
                out_workbook[name] = pd.DataFrame()
            else:
                out_workbook[name] = df.copy(deep=True)
        out_workbook["AV"] = av_df

        airpay_before_allocation_data = out_workbook
        other_count = max(0, len(out_workbook) - 2)  # exclude Today + AV
        rate1 = (m1 / len(pass1_df) * 100.0) if len(pass1_df) > 0 else 0.0
        rate2 = (m2 / len(pass2_df) * 100.0) if len(pass2_df) > 0 else 0.0
        airpay_before_allocation_result = (
            f"✅ Before Allocation complete (2 passes). "
            f"Pass 1 Updated Remark×IV: rows {len(pass1_df)}, "
            f"matched {m1} ({rate1:.1f}%), cells {c1}. "
            f"Pass 2 ×Day/Night Combined: rows {len(pass2_df)}, "
            f"matched {m2} ({rate2:.1f}%), cells {c2}. "
            f"Today: {len(today_df)} row(s) "
            f"(Remark in NTC/ATS/NTBP/Workable/Pending); "
            f"AV: {len(av_df)} row(s) (all other Remarks). "
            f"Agent Name→Agent 1 / Remark→Remark 1: "
            f"Today {today_xfer}, AV {av_xfer} row(s). "
            f"Payer→Remark NTC (Today only): {ntc_payer_rows} row(s). "
            f"Payer→Remark FAX (Today only, skip NTC/NTBP): {fax_payer_rows} row(s). "
            f"Payer→Remark Skygen (Today only): {skygen_payer_rows} row(s). "
            f"NTBP→Need to Allocate (Today only): {ntbp_today} row(s). "
            f"Output sheets: {len(out_workbook)} "
            f"(Today + AV + {other_count} other Eligible sheet(s)). "
            f"Keys: {', '.join(AIRPAY_BEFORE_ALLOCATION_KEY_COLUMNS)}."
        )
        return True, airpay_before_allocation_result
    except Exception as e:
        airpay_before_allocation_data = None
        airpay_before_allocation_result = (
            f"❌ Error building Before Allocation: {str(e)}"
        )
        return False, airpay_before_allocation_result


@app.route("/download_airpay_step5", methods=["POST"])
def download_airpay_step5():
    global airpay_step5_data
    if not airpay_step5_data:
        return jsonify({"error": "No combined Day/Night Shift data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = (
            f"Day Night Shift Combined {datetime.now().strftime('%m_%d_%Y')}.xlsx"
        )
    try:
        return _airpay_send_excel_download(airpay_step5_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_airpay_step6", methods=["POST"])
def download_airpay_step6():
    global airpay_step6_data
    if not airpay_step6_data:
        return jsonify({"error": "No IV Consolidate data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"IV Consolidate {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    try:
        return _airpay_send_excel_download(airpay_step6_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_airpay_before_allocation", methods=["POST"])
def download_airpay_before_allocation():
    global airpay_before_allocation_data
    if not airpay_before_allocation_data:
        return jsonify({"error": "No Before Allocation data to download"}), 400
    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"Before Allocation {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    try:
        return _airpay_send_excel_download(airpay_before_allocation_data, filename)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_airpay", methods=["POST"])
def reset_airpay():
    global airpay_result
    global airpay_step1_data, airpay_step1_filename, airpay_step1_result
    global airpay_step2_data, airpay_step2_filename, airpay_step2_result
    global airpay_step3_data, airpay_step3_filename, airpay_step3_result
    global airpay_step4_data, airpay_step4_filename, airpay_step4_result
    global airpay_eligible_data
    global airpay_step5_day_filename, airpay_step5_night_filename
    global airpay_step5_data, airpay_step5_result
    global airpay_step6_data, airpay_step6_filename, airpay_step6_result
    global airpay_before_allocation_data, airpay_before_allocation_result

    airpay_result = "🔄 AirPay Report reset successfully! All outputs cleared."
    airpay_step1_data = None
    airpay_step1_filename = None
    airpay_step1_result = None
    airpay_step2_data = None
    airpay_step2_filename = None
    airpay_step2_result = None
    airpay_step3_data = None
    airpay_step3_filename = None
    airpay_step3_result = None
    airpay_step4_data = None
    airpay_step4_filename = None
    airpay_step4_result = None
    airpay_eligible_data = None
    airpay_step5_day_filename = None
    airpay_step5_night_filename = None
    airpay_step5_data = None
    airpay_step5_result = None
    airpay_step6_data = None
    airpay_step6_filename = None
    airpay_step6_result = None
    airpay_before_allocation_data = None
    airpay_before_allocation_result = None
    return redirect("/comparison?tab=airpay")


def _mab_normalize_appt_date(value):
    """Normalize appointment date to MM/DD/YYYY (ignoring time) when parseable."""
    if value is None:
        return ""
    try:
        if pd.isna(value) and not isinstance(value, str):
            return ""
    except (ValueError, TypeError):
        pass
    s = str(value).strip()
    if not s or s.lower() in {"nan", "nat"}:
        return ""
    try:
        dt = pd.to_datetime(value, errors="coerce")
        if pd.notna(dt):
            return dt.strftime("%m/%d/%Y")
    except Exception:
        pass
    return s


def _mab_find_column(df, candidate_names):
    """Find column by exact normalized name match."""
    norm_to_col = {}
    for col in df.columns:
        key = str(col).strip().lower().replace("_", " ")
        key = re.sub(r"\s+", " ", key)
        norm_to_col[key] = col
    for name in candidate_names:
        key = str(name).strip().lower().replace("_", " ")
        key = re.sub(r"\s+", " ", key)
        if key in norm_to_col:
            return norm_to_col[key]
    return None


def _mab_dedupe_by_patient_id_with_priority(df):
    """
    Deduplicate by Patient ID and keep highest-priority remark row.
    Priority: NTC > NTBP > ATS > Workable.
    """
    patient_col = _mab_find_column(df, ["Patient ID", "PAT ID"])
    if patient_col is None or df.empty:
        return df.copy(), 0

    remark_col = _mab_find_column(df, ["Pending Remark", "Remark"])
    tmp = df.copy()
    tmp["_mab_pid"] = tmp[patient_col].fillna("").astype(str).str.strip().str.lower()
    if remark_col is not None:
        tmp["_mab_remark"] = (
            tmp[remark_col].fillna("").astype(str).str.strip().str.lower()
        )
    else:
        tmp["_mab_remark"] = ""

    priority_map = {"ntc": 0, "ntbp": 1, "ats": 2, "workable": 3}
    tmp["_mab_priority"] = tmp["_mab_remark"].apply(lambda v: priority_map.get(v, 100))
    tmp["_mab_idx"] = range(len(tmp))
    tmp = tmp.sort_values(by=["_mab_pid", "_mab_priority", "_mab_idx"], kind="stable")

    with_pid = tmp[tmp["_mab_pid"] != ""].copy()
    without_pid = tmp[tmp["_mab_pid"] == ""].copy()
    dedup_with_pid = with_pid.drop_duplicates(subset=["_mab_pid"], keep="first").copy()
    dedup = pd.concat([dedup_with_pid, without_pid], ignore_index=True)
    removed = len(tmp) - len(dedup)
    dedup = dedup.sort_values(by="_mab_idx", kind="stable")
    dedup = dedup[[c for c in dedup.columns if not c.startswith("_mab_")]].reset_index(
        drop=True
    )
    return dedup, removed


def _mab_apply_excluded_appointment_dates(df, excluded_dates):
    """Remove rows whose appointment date matches excluded Step 1C dates."""
    if df is None or df.empty or not excluded_dates:
        return df.copy() if df is not None else df, 0
    appt_col = _mab_find_column(df, ["Appointment Date", "Appointment", "Appt Date"])
    if appt_col is None:
        return df.copy(), 0

    excluded_set = set(str(v).strip() for v in excluded_dates if str(v).strip())
    if not excluded_set:
        return df.copy(), 0

    appt_norm = df[appt_col].apply(_mab_normalize_appt_date)
    keep_mask = ~appt_norm.isin(excluded_set)
    removed = int((~keep_mask).sum())
    return df[keep_mask].copy(), removed


def _mab_ensure_shift_column_position(df):
    """Ensure Shift exists between Agent Name and Supervisor."""
    if df is None or df.empty:
        return df.copy() if df is not None else df

    agent_col = _mab_find_column(df, ["Agent Name"])
    supervisor_col = _mab_find_column(df, ["Supervisor"])
    if agent_col is None or supervisor_col is None:
        return df.copy()

    out = df.copy()
    shift_col = _mab_find_column(out, ["Shift"])
    target_idx = out.columns.get_loc(agent_col) + 1
    if shift_col is None:
        out.insert(target_idx, "Shift", "")
        return out

    current_idx = out.columns.get_loc(shift_col)
    if current_idx == target_idx:
        return out

    shift_data = out[shift_col].copy()
    if shift_col != "Shift":
        out = out.drop(columns=[shift_col])
    else:
        out = out.drop(columns=["Shift"])
    agent_col = _mab_find_column(out, ["Agent Name"])
    if agent_col is None:
        return out
    target_idx = out.columns.get_loc(agent_col) + 1
    out.insert(target_idx, "Shift", shift_data)
    return out


@app.route("/upload_master_allocation_builder_step1", methods=["POST"])
def upload_master_allocation_builder_step1():
    global mab_step1_files, mab_result, mab_output, mab_step1_selected_sheets, mab_step1_unique_appointment_dates, mab_step1_excluded_appointment_dates, mab_step1_unique_remarks, mab_step1_excluded_remarks, mab_step1_work_done_data
    try:
        files = request.files.getlist("files")
        if not files or all((not f or f.filename == "") for f in files):
            mab_result = "❌ No file selected."
            return redirect("/comparison?tab=masterallocationbuilder")

        loaded_files = []
        for f in files:
            if not f or f.filename == "":
                continue
            original_name = secure_filename(f.filename)
            f.seek(0)
            engine = "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
            sheets = pd.read_excel(f, sheet_name=None, engine=engine)
            cleaned = {}
            for sn, df in sheets.items():
                df = df.copy()
                df.columns = df.columns.astype(str)
                df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
                cleaned[sn] = df
            sheet_names = list(cleaned.keys())
            if not sheet_names:
                mab_result = f"❌ No sheets found in '{original_name}'."
                return redirect("/comparison?tab=masterallocationbuilder")
            loaded_files.append(
                {
                    "filename": original_name,
                    "sheet_names": sheet_names,
                    "sheets": cleaned,
                    "selected_sheet": sheet_names[0],
                }
            )

        if not loaded_files:
            mab_result = "❌ No valid files uploaded."
            return redirect("/comparison?tab=masterallocationbuilder")

        mab_step1_files = loaded_files
        mab_step1_selected_sheets = {
            info["filename"]: info["selected_sheet"] for info in loaded_files
        }
        mab_step1_unique_appointment_dates = []
        mab_step1_excluded_appointment_dates = []
        mab_step1_unique_remarks = []
        mab_step1_excluded_remarks = []
        mab_step1_work_done_data = None
        mab_output = ""
        mab_result = f"✅ Uploaded {len(loaded_files)} file(s). Select one sheet per file and load Appointment Dates."
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_result = f"❌ Error uploading files: {str(e)}"
        mab_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/load_master_allocation_builder_step1_dates", methods=["POST"])
def load_master_allocation_builder_step1_dates():
    global mab_step1_files, mab_result, mab_step1_selected_sheets, mab_step1_unique_appointment_dates, mab_step1_excluded_appointment_dates, mab_step1_unique_remarks, mab_step1_excluded_remarks
    try:
        if not mab_step1_files:
            mab_result = "❌ No files uploaded for Master Allocation Builder."
            return redirect("/comparison?tab=masterallocationbuilder")

        all_dates = set()
        all_remarks = set()
        for i, info in enumerate(mab_step1_files):
            selected_sheet = request.form.get(f"sheet_{i}", "").strip()
            if not selected_sheet or selected_sheet not in info["sheets"]:
                selected_sheet = info["selected_sheet"]
            info["selected_sheet"] = selected_sheet
            mab_step1_selected_sheets[info["filename"]] = selected_sheet

            df = info["sheets"][selected_sheet]
            if "Appointment Date" not in df.columns:
                mab_result = (
                    f"❌ 'Appointment Date' column not found in file '{info['filename']}' sheet '{selected_sheet}'."
                )
                return redirect("/comparison?tab=masterallocationbuilder")
            normalized_dates = df["Appointment Date"].apply(_mab_normalize_appt_date)
            for d in normalized_dates.tolist():
                if d:
                    all_dates.add(d)
            if "Remark" in df.columns:
                remark_series = df["Remark"].fillna("").astype(str).str.strip()
                for remark in remark_series.tolist():
                    if remark:
                        all_remarks.add(remark)

        def _sort_key(date_text):
            dt = pd.to_datetime(date_text, errors="coerce")
            if pd.notna(dt):
                return (0, dt)
            return (1, str(date_text))

        mab_step1_unique_appointment_dates = sorted(all_dates, key=_sort_key)
        mab_step1_excluded_appointment_dates = []
        mab_step1_unique_remarks = sorted(all_remarks, key=lambda x: x.lower())
        mab_step1_excluded_remarks = []
        mab_result = (
            f"✅ Loaded {len(mab_step1_unique_appointment_dates)} unique Appointment Date value(s) and "
            f"{len(mab_step1_unique_remarks)} unique Remark value(s). "
            "Select values to exclude and generate Work Done file."
        )
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_result = f"❌ Error loading Appointment Dates: {str(e)}"
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/generate_master_allocation_builder_step1", methods=["POST"])
def generate_master_allocation_builder_step1():
    global mab_step1_files, mab_result, mab_output, mab_step1_selected_sheets, mab_step1_excluded_appointment_dates, mab_step1_excluded_remarks, mab_step1_work_done_data
    try:
        if not mab_step1_files:
            mab_result = "❌ No files uploaded for Master Allocation Builder."
            return redirect("/comparison?tab=masterallocationbuilder")

        excluded_dates = request.form.getlist("exclude_dates")
        excluded_set = set(str(v).strip() for v in excluded_dates if str(v).strip())
        mab_step1_excluded_appointment_dates = sorted(excluded_set)
        excluded_remarks = request.form.getlist("exclude_remarks")
        excluded_remark_set = set(
            str(v).strip().lower() for v in excluded_remarks if str(v).strip()
        )
        mab_step1_excluded_remarks = sorted(excluded_remark_set)

        output_lines = []
        output_lines.append("=" * 80)
        output_lines.append("MASTER ALLOCATION BUILDER - STEP 1")
        output_lines.append("=" * 80)

        selected_frames = []
        combined_cols = []
        seen_cols = set()
        total_rows_before = 0
        total_rows_after_date_filter = 0
        total_rows_after_remark_filter = 0

        for i, info in enumerate(mab_step1_files):
            selected_sheet = request.form.get(f"sheet_{i}", "").strip()
            if not selected_sheet or selected_sheet not in info["sheets"]:
                selected_sheet = info["selected_sheet"]
            info["selected_sheet"] = selected_sheet
            mab_step1_selected_sheets[info["filename"]] = selected_sheet

            df = info["sheets"][selected_sheet].copy()
            if "Appointment Date" not in df.columns:
                mab_result = (
                    f"❌ 'Appointment Date' column not found in file '{info['filename']}' sheet '{selected_sheet}'."
                )
                return redirect("/comparison?tab=masterallocationbuilder")

            total_rows_before += len(df)
            appt_norm = df["Appointment Date"].apply(_mab_normalize_appt_date)
            keep_date_mask = ~appt_norm.isin(excluded_set)
            filtered_df = df[keep_date_mask].copy()
            total_rows_after_date_filter += len(filtered_df)

            if "Remark" in filtered_df.columns and excluded_remark_set:
                remark_norm = (
                    filtered_df["Remark"].fillna("").astype(str).str.strip().str.lower()
                )
                filtered_df = filtered_df[~remark_norm.isin(excluded_remark_set)].copy()
            total_rows_after_remark_filter += len(filtered_df)

            for c in filtered_df.columns:
                if c not in seen_cols:
                    seen_cols.add(c)
                    combined_cols.append(c)
            selected_frames.append(filtered_df)

            output_lines.append(
                f"- {info['filename']} | Sheet: {selected_sheet} | Rows: {len(df)} -> {len(filtered_df)}"
            )

        aligned_frames = [f.reindex(columns=combined_cols) for f in selected_frames]
        work_done_df = (
            pd.concat(aligned_frames, ignore_index=True)
            if aligned_frames
            else pd.DataFrame(columns=combined_cols)
        )

        work_done_df, removed_duplicates = _mab_dedupe_by_patient_id_with_priority(
            work_done_df
        )
        work_done_df = _mab_ensure_shift_column_position(work_done_df)

        mab_step1_work_done_data = {"Work Done": work_done_df}
        output_lines.append("")
        output_lines.append(f"Total rows before exclusion: {total_rows_before}")
        output_lines.append(
            f"Rows after Appointment Date exclusion: {total_rows_after_date_filter}"
        )
        output_lines.append(
            f"Rows after Remark exclusion: {total_rows_after_remark_filter}"
        )
        output_lines.append(f"Excluded Appointment Dates: {len(excluded_set)}")
        output_lines.append(f"Excluded Remarks: {len(excluded_remark_set)}")
        output_lines.append(f"Duplicate patients removed: {removed_duplicates}")
        output_lines.append("✅ Work Done file generated and saved for next steps.")

        mab_output = "\n".join(output_lines)
        mab_result = f"✅ Step 1 completed successfully! Work Done rows: {len(work_done_df)}"
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_result = f"❌ Error generating Work Done file: {str(e)}"
        mab_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/download_master_allocation_builder_step1", methods=["POST"])
def download_master_allocation_builder_step1():
    global mab_step1_work_done_data
    if not mab_step1_work_done_data:
        return jsonify(
            {"error": "No Step 1 output available. Generate Work Done file first."}
        ), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Work Done {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in mab_step1_work_done_data.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df)
            return send_file(temp_path, as_attachment=True, download_name=filename)
        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download_master_allocation_builder_step1_combined", methods=["POST"])
def download_master_allocation_builder_step1_combined():
    global mab_step1_files, mab_step1_selected_sheets
    if not mab_step1_files:
        return jsonify({"error": "No Step 1 files uploaded."}), 400

    try:
        selected_frames = []
        combined_cols = []
        seen_cols = set()

        for i, info in enumerate(mab_step1_files):
            selected_sheet = request.form.get(f"sheet_{i}", "").strip()
            if not selected_sheet or selected_sheet not in info["sheets"]:
                selected_sheet = info.get("selected_sheet", "")
            if not selected_sheet or selected_sheet not in info["sheets"]:
                return jsonify(
                    {
                        "error": f"Invalid or missing selected sheet for '{info.get('filename', 'file')}'."
                    }
                ), 400

            info["selected_sheet"] = selected_sheet
            mab_step1_selected_sheets[info["filename"]] = selected_sheet
            df = info["sheets"][selected_sheet].copy()

            # Combine exactly as selected (no dedupe/filter/modification),
            # while preserving all columns across files.
            for c in df.columns:
                if c not in seen_cols:
                    seen_cols.add(c)
                    combined_cols.append(c)
            selected_frames.append(df)

        aligned_frames = [f.reindex(columns=combined_cols) for f in selected_frames]
        combined_df = (
            pd.concat(aligned_frames, ignore_index=True)
            if aligned_frames
            else pd.DataFrame(columns=combined_cols)
        )
        combined_df = _mab_ensure_shift_column_position(combined_df)

        filename = request.form.get("filename", "").strip()
        if not filename:
            date_str = datetime.now().strftime("%m_%d_%Y")
            filename = f"Step 1 Combined {date_str}.xlsx"
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"

        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                combined_df.to_excel(writer, sheet_name="Combined", index=False)
                _apply_imagen_excel_sheet_styling(writer, "Combined", combined_df)
            return send_file(temp_path, as_attachment=True, download_name=filename)
        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/upload_master_allocation_builder_step2", methods=["POST"])
def upload_master_allocation_builder_step2():
    global mab_step2_files, mab_step2_selected_sheets, mab_step2_filter_by, mab_step2_unique_filter_values, mab_step2_selected_filter_values, mab_step2_master_data, mab_step2_result, mab_step2_output
    global mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data, mab_step3_primary_sheet_name
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    try:
        files = request.files.getlist("files")
        if not files or all((not f or f.filename == "") for f in files):
            mab_step2_result = "❌ No file selected."
            return redirect("/comparison?tab=masterallocationbuilder")

        loaded_files = []
        for f in files:
            if not f or f.filename == "":
                continue
            original_name = secure_filename(f.filename)
            f.seek(0)
            engine = "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
            sheets = pd.read_excel(f, sheet_name=None, engine=engine)
            cleaned = {}
            for sn, df in sheets.items():
                df = df.copy()
                df.columns = df.columns.astype(str)
                df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
                cleaned[sn] = df
            sheet_names = list(cleaned.keys())
            if not sheet_names:
                mab_step2_result = f"❌ No sheets found in '{original_name}'."
                return redirect("/comparison?tab=masterallocationbuilder")
            loaded_files.append(
                {
                    "filename": original_name,
                    "sheet_names": sheet_names,
                    "sheets": cleaned,
                    "selected_sheet": sheet_names[0],
                }
            )

        if not loaded_files:
            mab_step2_result = "❌ No valid files uploaded."
            return redirect("/comparison?tab=masterallocationbuilder")

        mab_step2_files = loaded_files
        mab_step2_selected_sheets = {
            info["filename"]: info["selected_sheet"] for info in loaded_files
        }
        mab_step2_filter_by = "agent_name"
        mab_step2_unique_filter_values = []
        mab_step2_selected_filter_values = []
        mab_step2_master_data = None
        mab_step2_output = ""
        mab_step3_comparison_file = None
        mab_step3_result = None
        mab_step3_output = ""
        mab_step3_merged_data = None
        mab_step3_primary_sheet_name = None
        mab_step4_result = None
        mab_step4_output = ""
        mab_step4_final_data = None
        mab_step2_result = f"✅ Step 2: Uploaded {len(loaded_files)} file(s). Select sheets and load Agent Name values."
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_step2_result = f"❌ Error uploading Step 2 files: {str(e)}"
        mab_step2_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/load_master_allocation_builder_step2_values", methods=["POST"])
def load_master_allocation_builder_step2_values():
    global mab_step2_files, mab_step2_selected_sheets, mab_step2_filter_by, mab_step2_unique_filter_values, mab_step2_selected_filter_values, mab_step2_result
    try:
        if not mab_step2_files:
            mab_step2_result = "❌ No Step 2 files uploaded."
            return redirect("/comparison?tab=masterallocationbuilder")

        mab_step2_filter_by = "agent_name"
        target_candidates = ["Agent Name"]

        unique_values = set()
        for i, info in enumerate(mab_step2_files):
            selected_sheet = request.form.get(f"step2_sheet_{i}", "").strip()
            if not selected_sheet or selected_sheet not in info["sheets"]:
                selected_sheet = info["selected_sheet"]
            info["selected_sheet"] = selected_sheet
            mab_step2_selected_sheets[info["filename"]] = selected_sheet

            df = info["sheets"][selected_sheet]
            filter_col = _mab_find_column(df, target_candidates)
            if filter_col is None:
                mab_step2_result = f"❌ 'Agent Name' column not found in file '{info['filename']}' sheet '{selected_sheet}'."
                return redirect("/comparison?tab=masterallocationbuilder")

            values = df[filter_col].fillna("").astype(str).str.strip()
            for v in values.tolist():
                if v:
                    unique_values.add(v)

        mab_step2_unique_filter_values = sorted(unique_values, key=lambda x: x.lower())
        mab_step2_selected_filter_values = []
        mab_step2_result = (
            f"✅ Loaded {len(mab_step2_unique_filter_values)} unique Agent Name value(s). "
            "Select one or more Agent Name values to include and generate Previous Allocation Master file."
        )
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_step2_result = f"❌ Error loading Step 2 values: {str(e)}"
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/generate_master_allocation_builder_step2", methods=["POST"])
def generate_master_allocation_builder_step2():
    global mab_step2_files, mab_step2_selected_sheets, mab_step2_filter_by, mab_step2_selected_filter_values, mab_step2_master_data, mab_step2_result, mab_step2_output
    global mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data, mab_step3_primary_sheet_name
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    try:
        if not mab_step2_files:
            mab_step2_result = "❌ No Step 2 files uploaded."
            return redirect("/comparison?tab=masterallocationbuilder")

        mab_step2_filter_by = "agent_name"
        target_candidates = ["Agent Name"]
        label = "Agent Name"

        selected_values = request.form.getlist("step2_selected_values")
        selected_set = set(str(v).strip().lower() for v in selected_values if str(v).strip())
        if not selected_set:
            mab_step2_result = "❌ Select at least one Agent Name value to include."
            return redirect("/comparison?tab=masterallocationbuilder")
        mab_step2_selected_filter_values = sorted(selected_set)

        output_lines = [
            "=" * 80,
            "MASTER ALLOCATION BUILDER - STEP 2",
            "=" * 80,
            f"Filter basis: {label}",
            f"Selected values to include: {len(selected_set)}",
        ]

        selected_frames = []
        combined_cols = []
        seen_cols = set()
        total_rows_before = 0
        total_rows_after_filter = 0

        for i, info in enumerate(mab_step2_files):
            selected_sheet = request.form.get(f"step2_sheet_{i}", "").strip()
            if not selected_sheet or selected_sheet not in info["sheets"]:
                selected_sheet = info["selected_sheet"]
            info["selected_sheet"] = selected_sheet
            mab_step2_selected_sheets[info["filename"]] = selected_sheet

            df = info["sheets"][selected_sheet].copy()
            filter_col = _mab_find_column(df, target_candidates)
            if filter_col is None:
                mab_step2_result = f"❌ '{label}' column not found in file '{info['filename']}' sheet '{selected_sheet}'."
                return redirect("/comparison?tab=masterallocationbuilder")

            total_rows_before += len(df)
            filter_norm = df[filter_col].fillna("").astype(str).str.strip().str.lower()
            filtered_df = df[filter_norm.isin(selected_set)].copy()
            total_rows_after_filter += len(filtered_df)

            for c in filtered_df.columns:
                if c not in seen_cols:
                    seen_cols.add(c)
                    combined_cols.append(c)
            selected_frames.append(filtered_df)
            output_lines.append(
                f"- {info['filename']} | Sheet: {selected_sheet} | Rows: {len(df)} -> {len(filtered_df)}"
            )

        aligned_frames = [f.reindex(columns=combined_cols) for f in selected_frames]
        merged_df = (
            pd.concat(aligned_frames, ignore_index=True)
            if aligned_frames
            else pd.DataFrame(columns=combined_cols)
        )
        deduped_df, removed_duplicates = _mab_dedupe_by_patient_id_with_priority(merged_df)
        deduped_df = _mab_ensure_shift_column_position(deduped_df)

        mab_step2_master_data = {"Previous Allocation Master": deduped_df}
        mab_step3_comparison_file = None
        mab_step3_result = None
        mab_step3_output = ""
        mab_step3_merged_data = None
        mab_step3_primary_sheet_name = None
        mab_step4_result = None
        mab_step4_output = ""
        mab_step4_final_data = None
        output_lines.append("")
        output_lines.append(f"Total rows before filter: {total_rows_before}")
        output_lines.append(f"Rows after {label} filter: {total_rows_after_filter}")
        output_lines.append(f"Duplicate patients removed: {removed_duplicates}")
        output_lines.append(f"Final rows: {len(deduped_df)}")
        output_lines.append("✅ Previous Allocation Master file generated successfully.")
        mab_step2_output = "\n".join(output_lines)
        mab_step2_result = (
            "✅ Step 2 completed successfully! Previous Allocation Master file is ready."
        )
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_step2_result = f"❌ Error generating Step 2 output: {str(e)}"
        mab_step2_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/download_master_allocation_builder_step2", methods=["POST"])
def download_master_allocation_builder_step2():
    global mab_step2_master_data
    if not mab_step2_master_data:
        return jsonify(
            {
                "error": "No Step 2 output available. Generate Previous Allocation Master file first."
            }
        ), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Previous Allocation Master {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in mab_step2_master_data.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df)
            return send_file(temp_path, as_attachment=True, download_name=filename)
        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/upload_master_allocation_builder_step3", methods=["POST"])
def upload_master_allocation_builder_step3():
    global mab_step1_work_done_data, mab_step2_master_data, mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data, mab_step3_primary_sheet_name
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    try:
        if not mab_step1_work_done_data or "Work Done" not in mab_step1_work_done_data:
            mab_step3_result = "❌ Step 1 Work Done data not available. Complete Step 1 first."
            return redirect("/comparison?tab=masterallocationbuilder")
        if not mab_step2_master_data or "Previous Allocation Master" not in mab_step2_master_data:
            mab_step3_result = "❌ Step 2 output not available. Complete Step 2 first."
            return redirect("/comparison?tab=masterallocationbuilder")
        if "file" not in request.files:
            mab_step3_result = "❌ No file provided."
            return redirect("/comparison?tab=masterallocationbuilder")
        file = request.files["file"]
        if not file or file.filename == "":
            mab_step3_result = "❌ No file selected."
            return redirect("/comparison?tab=masterallocationbuilder")

        original_name = secure_filename(file.filename)
        file.seek(0)
        engine = "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
        sheets = pd.read_excel(file, sheet_name=None, engine=engine)
        cleaned = {}
        for sn, df in sheets.items():
            df = df.copy()
            df.columns = df.columns.astype(str)
            df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
            cleaned[sn] = df

        sheet_names = list(cleaned.keys())
        if not sheet_names:
            mab_step3_result = f"❌ No sheets found in '{original_name}'."
            return redirect("/comparison?tab=masterallocationbuilder")

        default_sheet = "Today" if "Today" in sheet_names else sheet_names[0]
        mab_step3_comparison_file = {
            "filename": original_name,
            "sheet_names": sheet_names,
            "sheets": cleaned,
            "selected_sheet": default_sheet,
        }
        mab_step3_primary_sheet_name = default_sheet
        mab_step3_output = ""
        mab_step3_merged_data = None
        mab_step4_result = None
        mab_step4_output = ""
        mab_step4_final_data = None
        mab_step3_result = (
            "✅ Step 3 file uploaded. Select a sheet and generate merged output."
        )
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_step3_result = f"❌ Error uploading Step 3 file: {str(e)}"
        mab_step3_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/generate_master_allocation_builder_step3", methods=["POST"])
def generate_master_allocation_builder_step3():
    global mab_step1_work_done_data, mab_step2_master_data, mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data, mab_step3_primary_sheet_name
    global mab_step1_excluded_appointment_dates
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    try:
        if not mab_step1_work_done_data or "Work Done" not in mab_step1_work_done_data:
            mab_step3_result = (
                "❌ Step 1 Work Done data not available. Generate Step 1 first."
            )
            return redirect("/comparison?tab=masterallocationbuilder")
        if not mab_step2_master_data or "Previous Allocation Master" not in mab_step2_master_data:
            mab_step3_result = "❌ Step 2 output not available. Generate Step 2 first."
            return redirect("/comparison?tab=masterallocationbuilder")
        if not mab_step3_comparison_file:
            mab_step3_result = "❌ Step 3 comparison file not uploaded."
            return redirect("/comparison?tab=masterallocationbuilder")

        selected_sheet = request.form.get("step3_sheet", "").strip()
        if (
            not selected_sheet
            or selected_sheet not in mab_step3_comparison_file["sheets"]
        ):
            selected_sheet = mab_step3_comparison_file["selected_sheet"]
        mab_step3_comparison_file["selected_sheet"] = selected_sheet
        mab_step3_primary_sheet_name = selected_sheet

        step1_df = mab_step1_work_done_data["Work Done"].copy()
        comparison_df = mab_step3_comparison_file["sheets"][selected_sheet].copy()

        step1_pid_col = _mab_find_column(step1_df, ["Patient ID", "PAT ID"])
        comp_pid_col = _mab_find_column(comparison_df, ["Patient ID", "PAT ID"])
        if step1_pid_col is None:
            mab_step3_result = "❌ 'Patient ID' column not found in Step 1 Work Done data."
            return redirect("/comparison?tab=masterallocationbuilder")
        if comp_pid_col is None:
            mab_step3_result = (
                f"❌ 'Patient ID' column not found in Step 3 file sheet '{selected_sheet}'."
            )
            return redirect("/comparison?tab=masterallocationbuilder")

        step1_pid_norm = (
            step1_df[step1_pid_col].fillna("").astype(str).str.strip().str.lower()
        )
        step1_pid_set = set(v for v in step1_pid_norm.tolist() if v)

        comp_pid_norm = (
            comparison_df[comp_pid_col].fillna("").astype(str).str.strip().str.lower()
        )
        overlap_mask = comp_pid_norm.isin(step1_pid_set)
        removed_overlap_count = int(overlap_mask.sum())
        comp_unique_df = comparison_df[~overlap_mask].copy()

        # Ensure one-row-per-Patient-ID for comparison-only leftovers.
        comp_unique_df["_mab_pid"] = (
            comp_unique_df[comp_pid_col].fillna("").astype(str).str.strip().str.lower()
        )
        with_pid = comp_unique_df[comp_unique_df["_mab_pid"] != ""].copy()
        without_pid = comp_unique_df[comp_unique_df["_mab_pid"] == ""].copy()
        comp_unique_dedup = with_pid.drop_duplicates(subset=["_mab_pid"], keep="first")
        removed_comp_internal_dups = len(with_pid) - len(comp_unique_dedup)
        comp_unique_df = pd.concat(
            [comp_unique_dedup, without_pid], ignore_index=True
        ).drop(columns=["_mab_pid"], errors="ignore")

        # Merge Step 1 full data + comparison-only unique rows.
        combined_cols = []
        seen = set()
        for c in list(step1_df.columns) + list(comp_unique_df.columns):
            if c not in seen:
                seen.add(c)
                combined_cols.append(c)
        final_df = pd.concat(
            [
                step1_df.reindex(columns=combined_cols),
                comp_unique_df.reindex(columns=combined_cols),
            ],
            ignore_index=True,
        )

        # Final safety dedupe by patient id (keep Step 1 first occurrence).
        final_pid_norm = (
            final_df[step1_pid_col].fillna("").astype(str).str.strip().str.lower()
        )
        tmp = final_df.copy()
        tmp["_mab_pid"] = final_pid_norm
        with_pid_final = tmp[tmp["_mab_pid"] != ""].copy()
        without_pid_final = tmp[tmp["_mab_pid"] == ""].copy()
        dedup_final = with_pid_final.drop_duplicates(subset=["_mab_pid"], keep="first")
        final_removed_by_safety = len(with_pid_final) - len(dedup_final)
        final_df = pd.concat(
            [dedup_final, without_pid_final], ignore_index=True
        ).drop(columns=["_mab_pid"], errors="ignore")

        # Enforce Step 1C date exclusions again after merge so excluded dates
        # cannot re-enter from non-Step-1 sources.
        final_df, removed_by_step1c = _mab_apply_excluded_appointment_dates(
            final_df, mab_step1_excluded_appointment_dates
        )
        final_df = _mab_ensure_shift_column_position(final_df)

        merged_workbook = {selected_sheet: final_df}
        for sn, sdf in mab_step3_comparison_file["sheets"].items():
            if sn == selected_sheet:
                continue
            merged_workbook[sn] = sdf.copy()
        mab_step3_merged_data = merged_workbook
        mab_step4_result = None
        mab_step4_output = ""
        mab_step4_final_data = None
        lines = [
            "=" * 80,
            "MASTER ALLOCATION BUILDER - STEP 3",
            "=" * 80,
            f"Step 1 rows: {len(step1_df)}",
            f"Comparison rows ({selected_sheet}): {len(comparison_df)}",
            f"Removed overlap rows from Comparison: {removed_overlap_count}",
            f"Removed internal Comparison duplicates: {removed_comp_internal_dups}",
            f"Final safety dedupe removals: {final_removed_by_safety}",
            f"Removed by Step 1C date exclusions: {removed_by_step1c}",
            f"Final merged rows: {len(final_df)}",
            "✅ Step 3 merged file generated successfully.",
        ]
        mab_step3_output = "\n".join(lines)
        mab_step3_result = "✅ Step 3 completed successfully! Merged output is ready."
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_step3_result = f"❌ Error generating Step 3 output: {str(e)}"
        mab_step3_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/download_master_allocation_builder_step3", methods=["POST"])
def download_master_allocation_builder_step3():
    global mab_step3_merged_data
    if not mab_step3_merged_data:
        return jsonify({"error": "No Step 3 output available. Generate Step 3 first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Master Allocation Builder Step-3 Merged {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in mab_step3_merged_data.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df)
            return send_file(temp_path, as_attachment=True, download_name=filename)
        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/generate_master_allocation_builder_step4", methods=["POST"])
def generate_master_allocation_builder_step4():
    global mab_step2_master_data, mab_step3_merged_data, mab_step3_primary_sheet_name, mab_step4_result, mab_step4_output, mab_step4_final_data
    global mab_step1_excluded_appointment_dates
    try:
        if (
            not mab_step2_master_data
            or "Previous Allocation Master" not in mab_step2_master_data
        ):
            mab_step4_result = "❌ Step 2 output not available. Generate Step 2 first."
            return redirect("/comparison?tab=masterallocationbuilder")
        if not mab_step3_merged_data:
            mab_step4_result = "❌ Step 3 output not available. Generate Step 3 first."
            return redirect("/comparison?tab=masterallocationbuilder")

        step2_df = mab_step2_master_data["Previous Allocation Master"].copy()
        primary_sheet_name = mab_step3_primary_sheet_name
        if not primary_sheet_name or primary_sheet_name not in mab_step3_merged_data:
            primary_sheet_name = next(iter(mab_step3_merged_data.keys()))
        step3_df = mab_step3_merged_data[primary_sheet_name].copy()

        step2_pid_col = _mab_find_column(step2_df, ["Patient ID", "PAT ID"])
        step3_pid_col = _mab_find_column(step3_df, ["Patient ID", "PAT ID"])
        if step2_pid_col is None:
            mab_step4_result = "❌ 'Patient ID' column not found in Step 2 output."
            return redirect("/comparison?tab=masterallocationbuilder")
        if step3_pid_col is None:
            mab_step4_result = "❌ 'Patient ID' column not found in Step 3 output."
            return redirect("/comparison?tab=masterallocationbuilder")

        step2_pid_norm = (
            step2_df[step2_pid_col].fillna("").astype(str).str.strip().str.lower()
        )
        step2_pid_set = set(v for v in step2_pid_norm.tolist() if v)

        step3_pid_norm = (
            step3_df[step3_pid_col].fillna("").astype(str).str.strip().str.lower()
        )
        overlap_mask = step3_pid_norm.isin(step2_pid_set)
        removed_overlap_from_step3 = int(overlap_mask.sum())
        step3_unique_df = step3_df[~overlap_mask].copy()

        # Deduplicate Step 3 leftovers by patient id.
        step3_unique_df["_mab_pid"] = (
            step3_unique_df[step3_pid_col]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.lower()
        )
        step3_with_pid = step3_unique_df[step3_unique_df["_mab_pid"] != ""].copy()
        step3_without_pid = step3_unique_df[step3_unique_df["_mab_pid"] == ""].copy()
        step3_with_pid_dedup = step3_with_pid.drop_duplicates(
            subset=["_mab_pid"], keep="first"
        )
        removed_internal_step3_dupes = len(step3_with_pid) - len(step3_with_pid_dedup)
        step3_unique_df = pd.concat(
            [step3_with_pid_dedup, step3_without_pid], ignore_index=True
        ).drop(columns=["_mab_pid"], errors="ignore")

        # Merge Step 2 complete dataset + Step 3 unique records.
        combined_cols = []
        seen = set()
        for c in list(step2_df.columns) + list(step3_unique_df.columns):
            if c not in seen:
                seen.add(c)
                combined_cols.append(c)
        merged_df = pd.concat(
            [
                step2_df.reindex(columns=combined_cols),
                step3_unique_df.reindex(columns=combined_cols),
            ],
            ignore_index=True,
        )

        # Final safety dedupe by patient id (prefer Step 2 order/rows first).
        final_pid_col = _mab_find_column(merged_df, ["Patient ID", "PAT ID"])
        final_removed_safety = 0
        if final_pid_col is not None:
            tmp = merged_df.copy()
            tmp["_mab_pid"] = (
                tmp[final_pid_col].fillna("").astype(str).str.strip().str.lower()
            )
            with_pid = tmp[tmp["_mab_pid"] != ""].copy()
            without_pid = tmp[tmp["_mab_pid"] == ""].copy()
            with_pid_dedup = with_pid.drop_duplicates(subset=["_mab_pid"], keep="first")
            final_removed_safety = len(with_pid) - len(with_pid_dedup)
            merged_df = pd.concat([with_pid_dedup, without_pid], ignore_index=True).drop(
                columns=["_mab_pid"], errors="ignore"
            )

        # Enforce Step 1C date exclusions on final master output as well.
        merged_df, removed_by_step1c = _mab_apply_excluded_appointment_dates(
            merged_df, mab_step1_excluded_appointment_dates
        )
        merged_df = _mab_ensure_shift_column_position(merged_df)

        final_workbook = {primary_sheet_name: merged_df}
        for sn, sdf in mab_step3_merged_data.items():
            if sn == primary_sheet_name:
                continue
            final_workbook[sn] = sdf.copy()
        mab_step4_final_data = final_workbook
        mab_step4_output = "\n".join(
            [
                "=" * 80,
                "MASTER ALLOCATION BUILDER - STEP 4",
                "=" * 80,
                f"Step 2 rows: {len(step2_df)}",
                f"Step 3 rows: {len(step3_df)}",
                f"Removed Step 3 overlaps with Step 2: {removed_overlap_from_step3}",
                f"Removed Step 3 internal duplicates: {removed_internal_step3_dupes}",
                f"Final safety dedupe removals: {final_removed_safety}",
                f"Removed by Step 1C date exclusions: {removed_by_step1c}",
                f"Final Master Allocation rows: {len(merged_df)}",
                "✅ Final Master Allocation file generated successfully.",
            ]
        )
        mab_step4_result = "✅ Step 4 completed successfully! Final output is ready."
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_step4_result = f"❌ Error generating Step 4 output: {str(e)}"
        mab_step4_output = ""
        return redirect("/comparison?tab=masterallocationbuilder")


@app.route("/download_master_allocation_builder_step4", methods=["POST"])
def download_master_allocation_builder_step4():
    global mab_step4_final_data
    if not mab_step4_final_data:
        return jsonify({"error": "No Step 4 output available. Generate Step 4 first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Final Master Allocation {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in mab_step4_final_data.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df)
            return send_file(temp_path, as_attachment=True, download_name=filename)
        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_master_allocation_builder", methods=["POST"])
def reset_master_allocation_builder():
    global mab_step1_files, mab_result, mab_output, mab_step1_selected_sheets, mab_step1_unique_appointment_dates, mab_step1_excluded_appointment_dates, mab_step1_unique_remarks, mab_step1_excluded_remarks, mab_step1_work_done_data
    global mab_step2_files, mab_step2_selected_sheets, mab_step2_filter_by, mab_step2_unique_filter_values, mab_step2_selected_filter_values, mab_step2_master_data, mab_step2_result, mab_step2_output
    global mab_step3_comparison_file, mab_step3_result, mab_step3_output, mab_step3_merged_data, mab_step3_primary_sheet_name
    global mab_step4_result, mab_step4_output, mab_step4_final_data
    try:
        mab_step1_files = []
        mab_result = "🔄 Master Allocation Builder reset successfully! All files and data have been cleared."
        mab_output = ""
        mab_step1_selected_sheets = {}
        mab_step1_unique_appointment_dates = []
        mab_step1_excluded_appointment_dates = []
        mab_step1_unique_remarks = []
        mab_step1_excluded_remarks = []
        mab_step1_work_done_data = None
        mab_step2_files = []
        mab_step2_selected_sheets = {}
        mab_step2_filter_by = "agent_name"
        mab_step2_unique_filter_values = []
        mab_step2_selected_filter_values = []
        mab_step2_master_data = None
        mab_step2_result = None
        mab_step2_output = ""
        mab_step3_comparison_file = None
        mab_step3_result = None
        mab_step3_output = ""
        mab_step3_merged_data = None
        mab_step3_primary_sheet_name = None
        mab_step4_result = None
        mab_step4_output = ""
        mab_step4_final_data = None
        return redirect("/comparison?tab=masterallocationbuilder")
    except Exception as e:
        mab_result = f"❌ Error resetting Master Allocation Builder: {str(e)}"
        return redirect("/comparison?tab=masterallocationbuilder")


def _remove_dup_cell_key(val):
    """Normalize a cell for duplicate-key matching; empty/NaN → ''."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (ValueError, TypeError):
        pass
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return ""
    return s.lower()


@app.route("/upload_remove_duplicate", methods=["POST"])
def upload_remove_duplicate():
    global remove_dup_data, remove_dup_filename, remove_dup_result, remove_dup_output
    global remove_dup_processed_data

    if "file" not in request.files:
        remove_dup_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=removeduplicate")

    file = request.files["file"]
    if file.filename == "":
        remove_dup_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=removeduplicate")

    try:
        filename = secure_filename(file.filename)
        file.seek(0)
        remove_dup_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")
        remove_dup_filename = filename
        remove_dup_result = f"✅ File uploaded successfully: {filename}"
        remove_dup_output = (
            f"Loaded {len(remove_dup_data)} sheet(s): "
            + ", ".join(remove_dup_data.keys())
        )
        remove_dup_processed_data = None
        return redirect("/comparison?tab=removeduplicate")
    except Exception as e:
        remove_dup_data = None
        remove_dup_filename = None
        remove_dup_processed_data = None
        remove_dup_result = f"❌ Error uploading file: {str(e)}"
        remove_dup_output = ""
        return redirect("/comparison?tab=removeduplicate")


@app.route("/load_remove_duplicate_columns", methods=["POST"])
def load_remove_duplicate_columns():
    global remove_dup_data

    if not remove_dup_data:
        return jsonify({"ok": False, "error": "No file uploaded"}), 400

    sheet_name = request.form.get("sheet", "")
    if not sheet_name or sheet_name not in remove_dup_data:
        return jsonify({"ok": False, "error": "Invalid sheet name"}), 400

    df = remove_dup_data[sheet_name]
    columns = [str(c) for c in df.columns]
    return jsonify({"ok": True, "columns": columns})


@app.route("/process_remove_duplicate", methods=["POST"])
def process_remove_duplicate():
    global remove_dup_data, remove_dup_result, remove_dup_output, remove_dup_processed_data

    if not remove_dup_data:
        remove_dup_result = "❌ Error: No file uploaded"
        return redirect("/comparison?tab=removeduplicate")

    try:
        sheet_name = request.form.get("sheet", "").strip()
        columns = request.form.getlist("columns")

        if not sheet_name or sheet_name not in remove_dup_data:
            remove_dup_result = "❌ Error: Invalid sheet name"
            return redirect("/comparison?tab=removeduplicate")

        if not columns:
            remove_dup_result = "❌ Error: Select at least one column"
            return redirect("/comparison?tab=removeduplicate")

        df = remove_dup_data[sheet_name].copy()
        missing = [c for c in columns if c not in df.columns]
        if missing:
            # Try match by stringified column names (Excel can yield non-str headers)
            col_map = {str(c): c for c in df.columns}
            resolved = []
            missing = []
            for c in columns:
                if c in df.columns:
                    resolved.append(c)
                elif c in col_map:
                    resolved.append(col_map[c])
                else:
                    missing.append(c)
            if missing:
                remove_dup_result = (
                    "❌ Error: Column(s) not found on sheet: " + ", ".join(missing)
                )
                return redirect("/comparison?tab=removeduplicate")
            columns = resolved

        keep_idx = []
        dup_idx = []
        blank_skipped = 0
        seen_keys = set()

        df = df.reset_index(drop=True)
        for i, row in df.iterrows():
            parts = [_remove_dup_cell_key(row.get(c)) for c in columns]
            if any(p == "" for p in parts):
                # Any blank selected column → skip duplicate logic; keep on sheet
                blank_skipped += 1
                keep_idx.append(i)
                continue
            key = "|".join(parts)
            if key in seen_keys:
                dup_idx.append(i)
            else:
                seen_keys.add(key)
                keep_idx.append(i)

        unique_df = df.iloc[keep_idx].reset_index(drop=True)
        duplicates_df = (
            df.iloc[dup_idx].reset_index(drop=True)
            if dup_idx
            else df.iloc[0:0].copy()
        )

        # Keep other original sheets; replace selected sheet; add Duplicates
        remove_dup_processed_data = {
            name: sheet_df.copy() for name, sheet_df in remove_dup_data.items()
        }
        remove_dup_processed_data[sheet_name] = unique_df

        dup_sheet_name = "Duplicates"
        if dup_sheet_name in remove_dup_processed_data and dup_sheet_name != sheet_name:
            suffix = 1
            while f"Duplicates_{suffix}" in remove_dup_processed_data:
                suffix += 1
            dup_sheet_name = f"Duplicates_{suffix}"
        remove_dup_processed_data[dup_sheet_name] = duplicates_df

        # Stable order: other sheets as uploaded, selected sheet updated, Duplicates last
        ordered = {}
        for name, sheet_df in remove_dup_data.items():
            if name == sheet_name:
                ordered[name] = unique_df
            else:
                ordered[name] = sheet_df.copy()
        ordered[dup_sheet_name] = duplicates_df
        remove_dup_processed_data = ordered

        lines = [
            "=" * 70,
            "REMOVE DUPLICATES — PROCESSING COMPLETE",
            "=" * 70,
            "",
            f"Sheet: {sheet_name}",
            f"Key columns: {' + '.join(columns)}",
            "",
            f"Original rows: {len(df)}",
            f"Unique rows kept on '{sheet_name}': {len(unique_df)}",
            f"  (includes {blank_skipped} row(s) skipped due to blank key column)",
            f"Duplicate rows moved to '{dup_sheet_name}': {len(duplicates_df)}",
            f"Unique keys seen: {len(seen_keys)}",
            "",
            "✅ First occurrence kept; later matches moved to Duplicates.",
        ]
        remove_dup_output = "\n".join(lines)
        remove_dup_result = (
            f"✅ Remove Duplicates completed successfully! "
            f"Kept {len(unique_df)} row(s) on '{sheet_name}', "
            f"moved {len(duplicates_df)} duplicate row(s) to '{dup_sheet_name}'."
        )
        return redirect("/comparison?tab=removeduplicate")

    except Exception as e:
        remove_dup_processed_data = None
        remove_dup_result = f"❌ Error processing data: {str(e)}"
        remove_dup_output = ""
        return redirect("/comparison?tab=removeduplicate")


@app.route("/download_remove_duplicate", methods=["POST"])
def download_remove_duplicate():
    global remove_dup_processed_data

    if not remove_dup_processed_data:
        return jsonify({"error": "No processed data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        filename = f"Remove Duplicates {datetime.now().strftime('%m_%d_%Y')}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")
        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in remove_dup_processed_data.items():
                    safe_sheet = str(sheet_name)[:31] or "Sheet1"
                    df.to_excel(writer, sheet_name=safe_sheet, index=False)
                    _apply_imagen_excel_sheet_styling(writer, safe_sheet, df)
            return send_file(temp_path, as_attachment=True, download_name=filename)
        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_remove_duplicate", methods=["POST"])
def reset_remove_duplicate():
    global remove_dup_data, remove_dup_filename, remove_dup_result, remove_dup_output
    global remove_dup_processed_data

    remove_dup_data = None
    remove_dup_filename = None
    remove_dup_result = (
        "🔄 Remove Duplicates reset successfully! All files and data have been cleared."
    )
    remove_dup_output = ""
    remove_dup_processed_data = None
    return redirect("/comparison?tab=removeduplicate")


@app.route("/upload_data_cleanser", methods=["POST"])
def upload_data_cleanser():
    global data_cleanser_data, data_cleanser_filename, data_cleanser_result, data_cleanser_output, data_cleanser_processed_data

    if "file" not in request.files:
        data_cleanser_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=datacleanser")

    file = request.files["file"]
    if file.filename == "":
        data_cleanser_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=datacleanser")

    try:
        filename = secure_filename(file.filename)
        file.seek(0)

        # Read Excel file with all sheets
        data_cleanser_data = pd.read_excel(file, sheet_name=None, engine="openpyxl")
        data_cleanser_filename = filename
        data_cleanser_result = f"✅ File uploaded successfully: {filename}"
        data_cleanser_output = f"Loaded {len(data_cleanser_data)} sheet(s): {', '.join(data_cleanser_data.keys())}"
        data_cleanser_processed_data = None

        return redirect("/comparison?tab=datacleanser")

    except Exception as e:
        data_cleanser_result = f"❌ Error uploading file: {str(e)}"
        data_cleanser_output = ""
        return redirect("/comparison?tab=datacleanser")


@app.route("/load_data_cleanser_columns", methods=["POST"])
def load_data_cleanser_columns():
    global data_cleanser_data

    if not data_cleanser_data:
        return jsonify({"ok": False, "error": "No file uploaded"}), 400

    sheet_name = request.form.get("sheet", "")
    if not sheet_name or sheet_name not in data_cleanser_data:
        return jsonify({"ok": False, "error": "Invalid sheet name"}), 400

    df = data_cleanser_data[sheet_name]
    columns = list(df.columns)

    return jsonify({"ok": True, "columns": columns})


@app.route("/load_data_cleanser_values", methods=["POST"])
def load_data_cleanser_values():
    global data_cleanser_data

    if not data_cleanser_data:
        return jsonify({"ok": False, "error": "No file uploaded"}), 400

    sheet_name = request.form.get("sheet", "")
    column_name = request.form.get("column", "")

    if not sheet_name or sheet_name not in data_cleanser_data:
        return jsonify({"ok": False, "error": "Invalid sheet name"}), 400

    df = data_cleanser_data[sheet_name]

    if column_name not in df.columns:
        return jsonify({"ok": False, "error": f"Column '{column_name}' not found"}), 400

    # Get unique values, excluding NaN
    unique_values = df[column_name].dropna().unique().tolist()
    # Convert to strings and sort
    unique_values = sorted([str(v).strip() for v in unique_values if str(v).strip()])

    return jsonify({"ok": True, "values": unique_values})


@app.route("/process_data_cleanser", methods=["POST"])
def process_data_cleanser():
    global data_cleanser_data, data_cleanser_result, data_cleanser_output, data_cleanser_processed_data

    if not data_cleanser_data:
        data_cleanser_result = "❌ Error: No file uploaded"
        return redirect("/comparison?tab=datacleanser")

    try:
        sheet_name = request.form.get("sheet", "")
        column_name = request.form.get("column", "")
        values_to_remove = request.form.getlist("values")
        removed_sheet_name = request.form.get(
            "removed_sheet_name", "Removed Data"
        ).strip()

        if not sheet_name or sheet_name not in data_cleanser_data:
            data_cleanser_result = "❌ Error: Invalid sheet name"
            return redirect("/comparison?tab=datacleanser")

        if not column_name:
            data_cleanser_result = "❌ Error: No column selected"
            return redirect("/comparison?tab=datacleanser")

        if not values_to_remove:
            data_cleanser_result = "❌ Error: No values selected for removal"
            return redirect("/comparison?tab=datacleanser")

        df = data_cleanser_data[sheet_name].copy()

        if column_name not in df.columns:
            data_cleanser_result = (
                f"❌ Error: Column '{column_name}' not found in sheet"
            )
            return redirect("/comparison?tab=datacleanser")

        # Convert values to remove to strings for matching
        values_to_remove_set = set(str(v).strip() for v in values_to_remove)

        # Create mask for rows to remove (exact match)
        mask = df[column_name].astype(str).str.strip().isin(values_to_remove_set)

        # Split into clean and removed data
        removed_df = df[mask].copy()
        clean_df = df[~mask].copy()

        # Create output workbook by keeping all original sheets.
        # Replace selected sheet with cleaned data, and add removed-data sheet.
        data_cleanser_processed_data = {
            name: sheet_df.copy() for name, sheet_df in data_cleanser_data.items()
        }
        data_cleanser_processed_data[sheet_name] = clean_df  # replace selected sheet

        # Avoid accidental overwrite when removed sheet name already exists.
        final_removed_sheet_name = removed_sheet_name
        if (
            final_removed_sheet_name in data_cleanser_processed_data
            and final_removed_sheet_name != sheet_name
        ):
            suffix = 1
            while (
                f"{removed_sheet_name}_{suffix}" in data_cleanser_processed_data
            ):
                suffix += 1
            final_removed_sheet_name = f"{removed_sheet_name}_{suffix}"
        data_cleanser_processed_data[final_removed_sheet_name] = removed_df

        # Generate output message
        output_lines = []
        output_lines.append("=" * 70)
        output_lines.append("DATA CLEANSER PROCESSING COMPLETE")
        output_lines.append("=" * 70)
        output_lines.append("")
        output_lines.append(f"Sheet: {sheet_name}")
        output_lines.append(f"Column: {column_name}")
        output_lines.append(f"Values removed: {', '.join(values_to_remove)}")
        output_lines.append("")
        output_lines.append(f"Original rows: {len(df)}")
        output_lines.append(f"Clean rows: {len(clean_df)}")
        output_lines.append(f"Removed rows: {len(removed_df)}")
        output_lines.append("")
        output_lines.append(f"✅ Clean data saved to sheet: {sheet_name}")
        output_lines.append(f"✅ Removed data saved to sheet: {final_removed_sheet_name}")
        output_lines.append(
            f"✅ Other original sheets kept as-is: {len(data_cleanser_processed_data) - 2}"
        )

        data_cleanser_output = "\n".join(output_lines)
        data_cleanser_result = f"✅ Data cleaning completed successfully! Removed {len(removed_df)} row(s) from '{column_name}' column."

        return redirect("/comparison?tab=datacleanser")

    except Exception as e:
        data_cleanser_result = f"❌ Error processing data: {str(e)}"
        data_cleanser_output = ""
        return redirect("/comparison?tab=datacleanser")


@app.route("/download_data_cleanser", methods=["POST"])
def download_data_cleanser():
    global data_cleanser_processed_data

    if not data_cleanser_processed_data:
        return jsonify({"error": "No processed data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Data Cleanser {date_str}.xlsx"

    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in data_cleanser_processed_data.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df)

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_data_cleanser", methods=["POST"])
def reset_data_cleanser():
    global data_cleanser_data, data_cleanser_filename, data_cleanser_result, data_cleanser_output, data_cleanser_processed_data

    try:
        data_cleanser_data = None
        data_cleanser_filename = None
        data_cleanser_result = "🔄 Data cleanser tool reset successfully! All files and data have been cleared."
        data_cleanser_output = ""
        data_cleanser_processed_data = None

        return redirect("/comparison?tab=datacleanser")

    except Exception as e:
        data_cleanser_result = f"❌ Error resetting data cleanser tool: {str(e)}"
        return redirect("/comparison?tab=datacleanser")


@app.route("/upload_agent_remark_transfer", methods=["POST"])
def upload_agent_remark_transfer():
    global agent_remark_transfer_data, agent_remark_transfer_filename, agent_remark_transfer_result, agent_remark_transfer_output, agent_remark_transfer_processed_data

    if "file" not in request.files:
        agent_remark_transfer_result = "❌ Error: No file provided"
        return redirect("/comparison?tab=agentremarktransfer")

    file = request.files["file"]
    if file.filename == "":
        agent_remark_transfer_result = "❌ Error: No file selected"
        return redirect("/comparison?tab=agentremarktransfer")

    try:
        filename = secure_filename(file.filename)
        file.seek(0)

        # Read Excel file with all sheets
        agent_remark_transfer_data = pd.read_excel(
            file, sheet_name=None, engine="openpyxl"
        )
        agent_remark_transfer_filename = filename
        agent_remark_transfer_result = f"✅ File uploaded successfully: {filename}"
        agent_remark_transfer_output = f"Loaded {len(agent_remark_transfer_data)} sheet(s): {', '.join(agent_remark_transfer_data.keys())}"
        agent_remark_transfer_processed_data = None

        return redirect("/comparison?tab=agentremarktransfer")

    except Exception as e:
        agent_remark_transfer_result = f"❌ Error uploading file: {str(e)}"
        agent_remark_transfer_output = ""
        return redirect("/comparison?tab=agentremarktransfer")


@app.route("/process_agent_remark_transfer", methods=["POST"])
def process_agent_remark_transfer():
    global agent_remark_transfer_data, agent_remark_transfer_result, agent_remark_transfer_output, agent_remark_transfer_processed_data

    if not agent_remark_transfer_data:
        agent_remark_transfer_result = "❌ Error: No file uploaded"
        return redirect("/comparison?tab=agentremarktransfer")

    try:
        sheet_name = request.form.get("sheet", "")
        selected_office_values = request.form.getlist("office_values")

        if not sheet_name or sheet_name not in agent_remark_transfer_data:
            agent_remark_transfer_result = "❌ Error: Invalid sheet name"
            return redirect("/comparison?tab=agentremarktransfer")

        df = agent_remark_transfer_data[sheet_name].copy()

        # Check if required columns exist
        agent_name_col = None
        remark_col = None

        # Find "Agent Name" column (case-insensitive, flexible matching)
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if "agent" in col_lower and "name" in col_lower:
                agent_name_col = col
                break

        # Find "Remark" column (case-insensitive, flexible matching)
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if col_lower == "remark" or col_lower == "remarks":
                remark_col = col
                break

        if not agent_name_col:
            agent_remark_transfer_result = f"❌ Error: 'Agent Name' column not found in sheet '{sheet_name}'. Available columns: {', '.join(df.columns.tolist())}"
            return redirect("/comparison?tab=agentremarktransfer")

        # Create "Remark" column if it doesn't exist
        if not remark_col:
            remark_col = "Remark"
            df[remark_col] = ""

        # Create "Agent 1" and "Remark 1" columns if they don't exist
        agent1_col = "Agent 1"
        remark1_col = "Remark 1"

        if agent1_col not in df.columns:
            df[agent1_col] = ""
        if remark1_col not in df.columns:
            df[remark1_col] = ""

        # Values to exclude (case-insensitive)
        exclude_values = ["need to allocate", "not to work"]

        # Process each row
        rows_processed = 0
        rows_skipped_empty = 0
        rows_skipped_excluded = 0

        for idx in df.index:
            agent_name_val = df.at[idx, agent_name_col]

            # Skip if Agent Name is empty/blank
            if pd.isna(agent_name_val) or str(agent_name_val).strip() == "":
                rows_skipped_empty += 1
                continue

            agent_name_str = str(agent_name_val).strip()

            # Check if value should be excluded (case-insensitive)
            agent_name_lower = agent_name_str.lower()
            if agent_name_lower in exclude_values:
                rows_skipped_excluded += 1
                continue

            # Copy Agent Name to Agent 1
            df.at[idx, agent1_col] = agent_name_str

            # Clear Agent Name
            df.at[idx, agent_name_col] = ""

            # Copy Remark to Remark 1 (if Remark exists and is not empty)
            if remark_col in df.columns:
                remark_val = df.at[idx, remark_col]
                if not pd.isna(remark_val) and str(remark_val).strip() != "":
                    df.at[idx, remark1_col] = str(remark_val).strip()
                # Note: We don't delete Remark column value as per requirements

            rows_processed += 1

        # Step 2: Check "Dental Primary Ins Carr" and set "Remark" to "Not to work" for specific insurance companies
        # Insurance companies that should have "Not to work" in Remark column
        insurance_companies_to_mark = [
            "Westfield Dental Membership",
            "Community Dental Associates",
            "Perio Membership Plan",
            "Westfield Dental",
            "Plan for Health",
            "Regarding Dentistry - Membership",
            "O'Bryan Advanced Dentistry Membership Pl",
            "SRD MEMBERSHIP",
            "OMAP in house",
        ]

        # Normalize insurance company names for case-insensitive matching
        insurance_companies_lower = [
            ic.lower().strip() for ic in insurance_companies_to_mark
        ]

        # Find "Dental Primary Ins Carr" column (case-insensitive, flexible matching)
        dental_primary_ins_col = None
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if "dental" in col_lower and "primary" in col_lower and "ins" in col_lower:
                dental_primary_ins_col = col
                break

        # Ensure "Remark" column exists (create if it doesn't)
        if remark_col not in df.columns:
            df[remark_col] = ""

        rows_marked_not_to_work = 0

        if dental_primary_ins_col:
            for idx in df.index:
                dental_primary_val = df.at[idx, dental_primary_ins_col]

                # Skip if Dental Primary Ins Carr is empty/blank
                if pd.isna(dental_primary_val) or str(dental_primary_val).strip() == "":
                    continue

                dental_primary_str = str(dental_primary_val).strip()
                dental_primary_lower = dental_primary_str.lower()

                # Check if it matches any of the insurance companies (case-insensitive)
                if dental_primary_lower in insurance_companies_lower:
                    # Set Remark to "Not to work" (overwrite existing value)
                    df.at[idx, remark_col] = "Not to work"
                    rows_marked_not_to_work += 1

        # Step 3: Set "OON 20%" = "YES" for selected Office Name values
        office_name_col = None
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if col_lower == "office name" or ("office" in col_lower and "name" in col_lower):
                office_name_col = col
                break

        oon_20_col = None
        for col in df.columns:
            col_norm = str(col).lower().strip().replace("_", " ")
            if col_norm == "oon 20%":
                oon_20_col = col
                break
        if oon_20_col is None:
            for col in df.columns:
                col_norm = str(col).lower().strip().replace("_", " ")
                if "oon" in col_norm and "20" in col_norm:
                    oon_20_col = col
                    break
        if oon_20_col is None:
            oon_20_col = "OON 20%"
            df[oon_20_col] = ""

        rows_marked_oon_yes = 0
        selected_office_set = set(
            str(v).strip().lower() for v in selected_office_values if str(v).strip()
        )
        if office_name_col and selected_office_set:
            for idx in df.index:
                office_val = df.at[idx, office_name_col]
                office_str = str(office_val).strip().lower() if pd.notna(office_val) else ""
                if office_str in selected_office_set:
                    if str(df.at[idx, oon_20_col]).strip().upper() != "YES":
                        rows_marked_oon_yes += 1
                    df.at[idx, oon_20_col] = "YES"

        # Store processed data (all sheets, but only selected sheet is modified)
        agent_remark_transfer_processed_data = agent_remark_transfer_data.copy()
        agent_remark_transfer_processed_data[sheet_name] = df

        # Generate output message
        output_lines = []
        output_lines.append("=" * 70)
        output_lines.append("AGENT & REMARK TRANSFER PROCESSING COMPLETE")
        output_lines.append("=" * 70)
        output_lines.append("")
        output_lines.append(f"Sheet: {sheet_name}")
        output_lines.append(f"Agent Name Column: {agent_name_col}")
        output_lines.append(f"Remark Column: {remark_col}")
        if dental_primary_ins_col:
            output_lines.append(
                f"Dental Primary Ins Carr Column: {dental_primary_ins_col}"
            )
        output_lines.append("")
        output_lines.append(f"Total rows: {len(df)}")
        output_lines.append(f"Rows processed: {rows_processed}")
        output_lines.append(f"Rows skipped (empty Agent Name): {rows_skipped_empty}")
        output_lines.append(f"Rows skipped (excluded values): {rows_skipped_excluded}")
        if dental_primary_ins_col:
            output_lines.append(
                f"Rows marked 'Not to work' (insurance match): {rows_marked_not_to_work}"
            )
        if selected_office_set:
            output_lines.append(
                f"Rows marked 'YES' in '{oon_20_col}' for selected Office Name values: {rows_marked_oon_yes}"
            )
        output_lines.append("")
        output_lines.append(f"✅ Agent Name values copied to '{agent1_col}'")
        output_lines.append(f"✅ Agent Name column cleared for processed rows")
        output_lines.append(f"✅ Remark values copied to '{remark1_col}'")
        output_lines.append(f"✅ Remark column preserved (not deleted)")
        if dental_primary_ins_col:
            output_lines.append(
                f"✅ Remark set to 'Not to work' for {rows_marked_not_to_work} row(s) with matching insurance companies"
            )
        if selected_office_set:
            output_lines.append(
                f"✅ Step 3 applied: Set '{oon_20_col}' = 'YES' for {rows_marked_oon_yes} row(s) matching selected Office Name values"
            )

        agent_remark_transfer_output = "\n".join(output_lines)
        agent_remark_transfer_result = f"✅ Transfer completed successfully! Processed {rows_processed} row(s) in sheet '{sheet_name}'."

        return redirect("/comparison?tab=agentremarktransfer")

    except Exception as e:
        agent_remark_transfer_result = f"❌ Error processing data: {str(e)}"
        agent_remark_transfer_output = ""
        return redirect("/comparison?tab=agentremarktransfer")


@app.route("/load_agent_remark_transfer_office_values", methods=["POST"])
def load_agent_remark_transfer_office_values():
    global agent_remark_transfer_data

    if not agent_remark_transfer_data:
        return jsonify({"ok": False, "error": "No file uploaded"}), 400

    sheet_name = request.form.get("sheet", "")
    if not sheet_name or sheet_name not in agent_remark_transfer_data:
        return jsonify({"ok": False, "error": "Invalid sheet name"}), 400

    df = agent_remark_transfer_data[sheet_name]

    office_col = None
    for col in df.columns:
        col_lower = str(col).strip().lower()
        if col_lower == "office name" or ("office" in col_lower and "name" in col_lower):
            office_col = col
            break

    if office_col is None:
        return jsonify({"ok": False, "error": "'Office Name' column not found"}), 400

    unique_values = (
        df[office_col]
        .dropna()
        .astype(str)
        .str.strip()
    )
    unique_values = sorted([v for v in unique_values.unique().tolist() if v])

    return jsonify({"ok": True, "values": unique_values})


@app.route("/download_agent_remark_transfer", methods=["POST"])
def download_agent_remark_transfer():
    if not agent_remark_transfer_processed_data:
        return jsonify({"error": "No processed data to download"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Agent Remark Transferred {date_str}.xlsx"

    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in agent_remark_transfer_processed_data.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df)

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_agent_remark_transfer", methods=["POST"])
def reset_agent_remark_transfer():
    global agent_remark_transfer_data, agent_remark_transfer_filename, agent_remark_transfer_result, agent_remark_transfer_output, agent_remark_transfer_processed_data

    try:
        agent_remark_transfer_data = None
        agent_remark_transfer_filename = None
        agent_remark_transfer_result = "🔄 Agent & Remark Transfer tool reset successfully! All files and data have been cleared."
        agent_remark_transfer_output = ""
        agent_remark_transfer_processed_data = None

        return redirect("/comparison?tab=agentremarktransfer")

    except Exception as e:
        agent_remark_transfer_result = (
            f"❌ Error resetting agent & remark transfer tool: {str(e)}"
        )
        return redirect("/comparison?tab=agentremarktransfer")


@app.route("/upload_consolidate", methods=["POST"])
def upload_consolidate():
    global consolidate_master_data, consolidate_daily_data, consolidate_master_filename, consolidate_daily_filename, consolidate_result, consolidate_output

    try:
        consolidate_output = ""
        output_lines = []

        # Check for both files
        if "master_file" not in request.files or "daily_file" not in request.files:
            consolidate_result = "❌ Error: Both Master Consolidate file and Daily Consolidated file are required."
            return redirect("/comparison?tab=consolidate")

        master_file = request.files["master_file"]
        daily_file = request.files["daily_file"]

        if master_file.filename == "" or daily_file.filename == "":
            consolidate_result = "❌ Error: Both files must be selected."
            return redirect("/comparison?tab=consolidate")

        # Save and read master file
        master_filename = secure_filename(master_file.filename)
        master_filepath = os.path.join("/tmp", master_filename)
        master_file.save(master_filepath)

        # Save and read daily file
        daily_filename = secure_filename(daily_file.filename)
        daily_filepath = os.path.join("/tmp", daily_filename)
        daily_file.save(daily_filepath)

        # Read Excel files (all sheets from master to preserve workbook; specific sheet from daily)
        output_lines.append("=" * 80)
        output_lines.append("CONSOLIDATE REPORT - FILE PROCESSING")
        output_lines.append("=" * 80)
        output_lines.append(f"\nMaster File: {master_filename}")
        output_lines.append(f"Daily File: {daily_filename}")
        output_lines.append(
            f"Processing Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )

        # Load master workbook (all sheets)
        master_xls = pd.ExcelFile(master_filepath)
        consolidate_master_data = {}
        for sheet in master_xls.sheet_names:
            consolidate_master_data[sheet] = pd.read_excel(
                master_filepath, sheet_name=sheet
            )

        # Ensure we have a 'consolidated' sheet in master (create empty if missing)
        master_has_consolidated = "consolidated" in consolidate_master_data
        if not master_has_consolidated:
            consolidate_master_data["consolidated"] = pd.DataFrame()

        # Load only the required sheet from daily
        try:
            daily_all_agent_df = pd.read_excel(
                daily_filepath, sheet_name="All Agent Data"
            )
        except Exception as e:
            consolidate_result = f"❌ Error: Could not find/read sheet 'All Agent Data' in Daily Consolidated File. Details: {str(e)}"
            return redirect("/comparison?tab=consolidate")

        consolidate_master_filename = master_filename
        consolidate_daily_filename = daily_filename

        output_lines.append(f"\n✅ Master file loaded successfully")
        output_lines.append(f"   Sheets: {', '.join(consolidate_master_data.keys())}")
        output_lines.append(
            f"   Consolidated sheet present: {'Yes' if master_has_consolidated else 'No (created)'}"
        )

        output_lines.append(f"\n✅ Daily file loaded successfully")
        output_lines.append(f"   Using sheet: All Agent Data")
        output_lines.append(f"   Rows in daily sheet: {len(daily_all_agent_df)}")

        # Normalize Appointment Date in daily sheet to MM/DD/YYYY if present
        def normalize_appointment_date(df):
            col = None
            # Exact name first, then case-insensitive search fallback
            if "Appointment Date" in df.columns:
                col = "Appointment Date"
            else:
                for c in df.columns:
                    if str(c).strip().lower() == "appointment date".lower():
                        col = c
                        break
            if col is not None:
                try:
                    df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime(
                        "%m/%d/%Y"
                    )
                except Exception:
                    # Best-effort; leave values as-is on failure
                    pass
            return df

        daily_all_agent_df = normalize_appointment_date(daily_all_agent_df)

        # Append daily data to master's 'consolidated' sheet
        master_consolidated_df = consolidate_master_data.get(
            "consolidated", pd.DataFrame()
        )

        # Align columns to union of both DataFrames
        combined_columns = list(
            {
                *map(str, master_consolidated_df.columns),
                *map(str, daily_all_agent_df.columns),
            }
        )
        master_consolidated_aligned = master_consolidated_df.reindex(
            columns=combined_columns
        )
        daily_all_agent_aligned = daily_all_agent_df.reindex(columns=combined_columns)

        appended_df = pd.concat(
            [master_consolidated_aligned, daily_all_agent_aligned], ignore_index=True
        )

        # Identify duplicates by 'Patient ID' across the combined data
        pid_col = None
        if "Patient ID" in appended_df.columns:
            pid_col = "Patient ID"
        else:
            # Fallbacks commonly used in this project
            for alt in ["PATID", "Pat ID", "PatientID", "patient id", "patid"]:
                if alt in appended_df.columns:
                    pid_col = alt
                    break

        duplicates_df = pd.DataFrame()
        if pid_col is not None:
            dup_mask = appended_df.duplicated(subset=[pid_col], keep=False)
            duplicates_df = appended_df[dup_mask].copy()
            # Keep only first occurrence in consolidated sheet
            consolidated_unique_df = appended_df.drop_duplicates(
                subset=[pid_col], keep="first"
            ).copy()
        else:
            # If no patient id column found, proceed without duplicate handling
            consolidated_unique_df = appended_df.copy()
            output_lines.append(
                "\n⚠️  'Patient ID' column not found. Skipping duplicate detection."
            )

        # Update in-memory workbook
        consolidate_master_data["consolidated"] = consolidated_unique_df
        if not duplicates_df.empty:
            consolidate_master_data["Duplicate"] = duplicates_df
            output_lines.append(
                f"\n🧬 Duplicates found on '{pid_col}': {len(duplicates_df)} rows (written to 'Duplicate' sheet)"
            )
        else:
            output_lines.append("\n✅ No duplicates detected by 'Patient ID'.")

        output_lines.append("\n" + "=" * 80)
        output_lines.append("✅ CONSOLIDATION COMPLETE")
        output_lines.append("=" * 80)
        output_lines.append(
            f"Rows in master 'consolidated' before: {len(master_consolidated_df)}"
        )
        output_lines.append(f"Rows appended from daily: {len(daily_all_agent_df)}")
        output_lines.append(
            f"Rows in 'consolidated' after: {len(consolidate_master_data['consolidated'])}"
        )
        output_lines.append("\nReady to download consolidated file.")

        consolidate_output = "\n".join(output_lines)
        consolidate_result = (
            f"✅ Consolidation complete successfully!\n\n{consolidate_output}"
        )

        return redirect("/comparison?tab=consolidate")

    except Exception as e:
        consolidate_result = f"❌ Error processing consolidation: {str(e)}"
        consolidate_output = f"Error: {str(e)}"
        return redirect("/comparison?tab=consolidate")


@app.route("/download_consolidate", methods=["POST"])
def download_consolidate():
    global consolidate_master_data, consolidate_master_filename

    try:
        if not consolidate_master_data:
            return "No consolidate data available", 400

        filename = request.form.get("filename", "").strip()
        if not filename:
            date_str = datetime.now().strftime("%m_%d_%Y")
            filename = f"Consolidated Report {date_str}.xlsx"
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"

        # Create Excel file with all sheets
        output_path = os.path.join("/tmp", filename)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, df in consolidate_master_data.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False)

        return send_file(output_path, as_attachment=True, download_name=filename)

    except Exception as e:
        return f"Error downloading file: {str(e)}", 500


@app.route("/download_consolidate_consolidated_only", methods=["POST"])
def download_consolidate_consolidated_only():
    """Download only the merged 'consolidated' sheet."""
    global consolidate_master_data

    try:
        if not consolidate_master_data or "consolidated" not in consolidate_master_data:
            return "No consolidated data available", 400

        filename = request.form.get("filename", "").strip()
        if not filename:
            date_str = datetime.now().strftime("%m_%d_%Y")
            filename = f"Consolidated Only {date_str}.xlsx"
        if not filename.endswith(".xlsx"):
            filename += ".xlsx"

        output_path = os.path.join("/tmp", filename)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            consolidate_master_data["consolidated"].to_excel(
                writer, sheet_name="consolidated", index=False
            )

        return send_file(output_path, as_attachment=True, download_name=filename)

    except Exception as e:
        return f"Error downloading consolidated sheet: {str(e)}", 500


@app.route("/reset_consolidate", methods=["POST"])
def reset_consolidate():
    global consolidate_master_data, consolidate_daily_data, consolidate_master_filename, consolidate_daily_filename, consolidate_result, consolidate_output

    try:
        consolidate_master_data = None
        consolidate_daily_data = None
        consolidate_master_filename = None
        consolidate_daily_filename = None
        consolidate_result = "🔄 Consolidate report tool reset successfully! All files and data have been cleared."
        consolidate_output = ""

        return redirect("/comparison?tab=consolidate")

    except Exception as e:
        consolidate_result = f"❌ Error resetting consolidate report tool: {str(e)}"
        return redirect("/comparison?tab=consolidate")


@app.route("/upload_reallocation", methods=["POST"])
def upload_reallocation():
    global reallocation_consolidate_data, reallocation_blank_data, reallocation_consolidate_filename, reallocation_blank_filename, reallocation_result, reallocation_output, reallocation_merged_data, reallocation_available_remarks, reallocation_selected_remarks, reallocation_available_agents, reallocation_selected_agents

    try:
        reallocation_output = ""
        reallocation_merged_data = None
        output_lines = []

        # Read selections (if any)
        selected_remarks = request.form.getlist("remarks_filter")
        selected_agents = request.form.getlist("agent_filter")
        reallocation_selected_remarks = selected_remarks
        reallocation_selected_agents = selected_agents

        # Files may be provided in steps; load any provided, keep previous if not
        consolidate_file = request.files.get("consolidate_file")
        blank_file = request.files.get("blank_file")

        # Save and read consolidate file if provided
        if consolidate_file and consolidate_file.filename:
            consolidate_filename = secure_filename(consolidate_file.filename)
            consolidate_filepath = os.path.join("/tmp", consolidate_filename)
            consolidate_file.save(consolidate_filepath)
            # Load consolidate file
            consolidate_xls = pd.ExcelFile(consolidate_filepath)
            reallocation_consolidate_data = {}
            for sheet in consolidate_xls.sheet_names:
                reallocation_consolidate_data[sheet] = pd.read_excel(
                    consolidate_filepath, sheet_name=sheet
                )
            reallocation_consolidate_filename = consolidate_filename

        # Save and read blank allocation file if provided
        if blank_file and blank_file.filename:
            blank_filename = secure_filename(blank_file.filename)
            blank_filepath = os.path.join("/tmp", blank_filename)
            blank_file.save(blank_filepath)
            blank_xls = pd.ExcelFile(blank_filepath)
            reallocation_blank_data = {}
            for sheet in blank_xls.sheet_names:
                reallocation_blank_data[sheet] = pd.read_excel(
                    blank_filepath, sheet_name=sheet
                )
            reallocation_blank_filename = blank_filename
        # Log processing info
        output_lines.append("=" * 80)
        output_lines.append("REALLOCATION DATA GENERATION - FILE PROCESSING")
        output_lines.append("=" * 80)
        output_lines.append(
            f"\nConsolidate File: {reallocation_consolidate_filename or 'Not provided'}"
        )
        output_lines.append(
            f"Blank Allocation File: {reallocation_blank_filename or 'Not provided'}"
        )
        output_lines.append(
            f"Processing Time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )

        if reallocation_consolidate_data:
            output_lines.append(f"\n✅ Consolidate file loaded successfully")
            output_lines.append(
                f"   Sheets: {', '.join(reallocation_consolidate_data.keys())}"
            )
            output_lines.append(
                f"   Total rows: {sum(len(df) for df in reallocation_consolidate_data.values())}"
            )
        if reallocation_blank_data:
            output_lines.append(f"\n✅ Blank allocation file loaded successfully")
            output_lines.append(
                f"   Sheets: {', '.join(reallocation_blank_data.keys())}"
            )
            output_lines.append(
                f"   Total rows: {sum(len(df) for df in reallocation_blank_data.values())}"
            )

        # STEP 1: Align remarks in consolidate file
        output_lines.append("\n" + "=" * 80)
        output_lines.append("STEP 1: ALIGNING REMARKS")
        output_lines.append("=" * 80)

        total_remarks_aligned = 0
        for sheet_name, df in (reallocation_consolidate_data or {}).items():
            if "Remark" in df.columns:
                # Apply remark alignment
                original_remarks = df["Remark"].copy()
                df["Remark"] = df["Remark"].apply(align_remark)

                # Count how many were changed
                changed_count = (original_remarks != df["Remark"]).sum()
                total_remarks_aligned += changed_count

                reallocation_consolidate_data[sheet_name] = df

                if changed_count > 0:
                    output_lines.append(f"\n📄 Sheet '{sheet_name}':")
                    output_lines.append(f"   ✓ Remarks aligned: {changed_count} rows")
            else:
                output_lines.append(
                    f"\n⚠️  Sheet '{sheet_name}': 'Remark' column not found"
                )

        output_lines.append(
            f"\n✅ Total remarks aligned across all sheets: {total_remarks_aligned}"
        )

        # Build available remark/agent lists from All Agent Data (if present)
        reallocation_available_remarks = []
        reallocation_available_agents = []
        if (
            reallocation_consolidate_data
            and "All Agent Data" in reallocation_consolidate_data
        ):
            df_all = reallocation_consolidate_data["All Agent Data"]
            if "Remark" in df_all.columns:
                remarks_series = df_all["Remark"].dropna()
                reallocation_available_remarks = sorted(
                    pd.Series(remarks_series.astype(str).str.strip().unique()).tolist()
                )
                output_lines.append(
                    f"\n📚 Available remarks detected: {len(reallocation_available_remarks)}"
                )
            if "Agent Name" in df_all.columns:
                agents_series = df_all["Agent Name"].dropna()
                reallocation_available_agents = sorted(
                    pd.Series(agents_series.astype(str).str.strip().unique()).tolist()
                )
                output_lines.append(
                    f"📚 Available agents detected: {len(reallocation_available_agents)}"
                )

        # If no selections and blank file not yet loaded, prompt user and stop early
        if (not selected_remarks and not selected_agents) or (
            not reallocation_blank_data
        ):
            reallocation_output = "\n".join(output_lines)
            if not selected_remarks and not selected_agents:
                reallocation_result = "ℹ️ Data loaded. Please select remarks and/or agents, then click Generate."
            elif not reallocation_blank_data:
                reallocation_result = (
                    "ℹ️ Consolidate loaded. Please upload the Blank Allocation file."
                )
            return redirect("/comparison?tab=reallocation")

        # STEP 2: Merge consolidate into blank allocation file
        output_lines.append("\n" + "=" * 80)
        output_lines.append("STEP 2: MERGING INTO BLANK ALLOCATION FILE")
        output_lines.append("=" * 80)

        merged_data = {}

        # Get the "All Agent Data" sheet from consolidate file
        if "All Agent Data" not in reallocation_consolidate_data:
            raise Exception(
                "'All Agent Data' sheet not found in Current Consolidate File"
            )

        cons_df = reallocation_consolidate_data["All Agent Data"]
        remark_filtered = pd.DataFrame(columns=cons_df.columns)
        agent_workable_filtered = pd.DataFrame(columns=cons_df.columns)

        # Apply remark filter (if any)
        if selected_remarks:
            remark_filtered = cons_df[
                cons_df["Remark"].astype(str).isin(selected_remarks)
            ]
        output_lines.append(
            f"\n🔎 Applied remark filter: {len(selected_remarks)} selected; rows after remark filter: {len(remark_filtered)}"
        )

        # Apply agent+Workable filter (if any)
        if selected_agents:
            agent_workable_filtered = cons_df[
                (cons_df.get("Remark", "").astype(str) == "Workable")
                & (cons_df.get("Agent Name", "").astype(str).isin(selected_agents))
            ]
        output_lines.append(
            f"🔎 Applied agent+Workable filter: {len(selected_agents)} selected; rows after agent filter: {len(agent_workable_filtered)}"
        )

        # Union of remark filter and agent-workable filter
        cons_df = pd.concat(
            [remark_filtered, agent_workable_filtered], ignore_index=True
        )
        output_lines.append(f"📦 Rows after union of filters: {len(cons_df)}")
        output_lines.append(
            f"\n📄 Source: 'All Agent Data' from consolidate ({len(cons_df)} rows)"
        )

        # Get the first sheet from blank allocation file (either "Today" or "Sheet1")
        blank_sheet_names = list(reallocation_blank_data.keys())
        if not blank_sheet_names:
            raise Exception("Blank Allocation File has no sheets")

        target_sheet_name = blank_sheet_names[0]
        blank_df = reallocation_blank_data[target_sheet_name]
        output_lines.append(
            f"📄 Target: '{target_sheet_name}' from blank allocation ({len(blank_df)} rows)"
        )

        # Align columns to the union of both: blank sheet order first, then any
        # consolidate-only columns in consolidate order (set union shuffles columns).
        blank_df_named = blank_df.rename(columns=str)
        cons_df_named = cons_df.rename(columns=str)
        blank_cols = list(blank_df_named.columns)
        cons_cols = list(cons_df_named.columns)
        seen = set(blank_cols)
        combined_cols = list(blank_cols)
        for c in cons_cols:
            if c not in seen:
                combined_cols.append(c)
                seen.add(c)
        blank_aligned = blank_df_named.reindex(columns=combined_cols)
        cons_aligned = cons_df_named.reindex(columns=combined_cols)

        # Merge: append consolidate data to blank allocation data
        merged_df = pd.concat([blank_aligned, cons_aligned], ignore_index=True)
        merged_data[target_sheet_name] = merged_df

        output_lines.append(
            f"\n✅ Merged into '{target_sheet_name}': {len(merged_df)} total rows"
        )
        output_lines.append(f"   - From blank allocation: {len(blank_df)} rows")
        output_lines.append(
            f"   - From consolidate (All Agent Data): {len(cons_df)} rows"
        )

        # STEP 3: Remove duplicates based on composite key
        output_lines.append("\n" + "=" * 80)
        output_lines.append("STEP 3: REMOVING DUPLICATES")
        output_lines.append("=" * 80)

        rows_before_dedup = len(merged_df)

        # Check if required columns exist
        if (
            "Patient ID" not in merged_df.columns
            or "Dental Primary Ins Carr" not in merged_df.columns
        ):
            raise Exception(
                "Required columns not found: 'Patient ID' and/or 'Dental Primary Ins Carr'"
            )

        # Create composite key by concatenating Patient ID + Dental Primary Ins Carr
        # Store original index to restore order later
        merged_df["__original_index__"] = range(len(merged_df))
        merged_df["__composite_key__"] = merged_df["Patient ID"].astype(
            str
        ) + merged_df["Dental Primary Ins Carr"].astype(str)

        # Sort by composite key (groups duplicates together)
        merged_df_sorted = merged_df.sort_values(
            by="__composite_key__", na_position="last"
        )

        # Keep last occurrence (remove=first occurrences, keep=last)
        deduplicated_df = merged_df_sorted.drop_duplicates(
            subset=["__composite_key__"], keep="last"
        )

        # Restore original order
        deduplicated_df = deduplicated_df.sort_values(by="__original_index__")

        # Remove temporary columns (composite key and original index)
        deduplicated_df = deduplicated_df.drop(
            columns=["__composite_key__", "__original_index__"]
        )

        rows_after_dedup = len(deduplicated_df)
        rows_removed = rows_before_dedup - rows_after_dedup

        output_lines.append(f"\n📊 Deduplication Statistics:")
        output_lines.append(f"   - Rows before deduplication: {rows_before_dedup}")
        output_lines.append(f"   - Rows after deduplication: {rows_after_dedup}")
        output_lines.append(f"   - Duplicate rows removed: {rows_removed}")

        # STEP 4: Clear Agent Name except for Workable rows with selected agents
        if "Agent Name" in deduplicated_df.columns:
            mask_keep_agent = (deduplicated_df.get("Remark", "") == "Workable") & (
                deduplicated_df.get("Agent Name", "").astype(str).isin(selected_agents)
            )
            deduplicated_df.loc[~mask_keep_agent, "Agent Name"] = ""
            output_lines.append(
                f"\n🧹 Cleared 'Agent Name' except for Workable rows of selected agents (kept: {mask_keep_agent.sum()} rows)"
            )

        merged_data[target_sheet_name] = deduplicated_df

        # Add any other sheets from blank allocation file (keep as-is)
        for sheet_name, df in reallocation_blank_data.items():
            if sheet_name not in merged_data:
                merged_data[sheet_name] = df.copy()
                output_lines.append(
                    f"\n➕ Kept '{sheet_name}' from blank allocation ({len(df)} rows)"
                )

        reallocation_merged_data = merged_data

        output_lines.append("\n" + "=" * 80)
        output_lines.append("✅ GENERATION COMPLETE")
        output_lines.append("=" * 80)
        output_lines.append(f"Total merged sheets: {len(merged_data)}")
        output_lines.append(
            f"Rows in merged workbook: {sum(len(df) for df in merged_data.values())}"
        )
        output_lines.append("\nReady to download reallocation file.")

        reallocation_output = "\n".join(output_lines)
        reallocation_result = f"✅ Reallocation data generation complete successfully!\n\n{reallocation_output}"

        return redirect("/comparison?tab=reallocation")

    except Exception as e:
        reallocation_result = f"❌ Error processing reallocation: {str(e)}"
        reallocation_output = f"Error: {str(e)}"
        return redirect("/comparison?tab=reallocation")


@app.route("/download_reallocation", methods=["POST"])
def download_reallocation():
    # Prefer merged data; fallback to consolidate data
    data_to_write = reallocation_merged_data or reallocation_consolidate_data
    if not data_to_write:
        return jsonify({"error": "No reallocation data available"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Generate Reallocation Data {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in data_to_write.items():
                    df_clean = df.copy()

                    # Ensure Relationship column exists between Group Number and Category.
                    group_number_col = None
                    category_col = None
                    for col in df_clean.columns:
                        col_norm = str(col).strip().lower().replace("_", " ")
                        if col_norm == "group number":
                            group_number_col = col
                        elif col_norm == "category":
                            category_col = col
                    if group_number_col and category_col:
                        relationship_col = None
                        for col in df_clean.columns:
                            if str(col).strip().lower() == "relationship":
                                relationship_col = col
                                break

                        group_idx = df_clean.columns.get_loc(group_number_col)
                        if relationship_col is None:
                            # Place right after Group Number (i.e., before Category in typical layout).
                            df_clean.insert(group_idx + 1, "Relationship", "")
                        else:
                            rel_idx = df_clean.columns.get_loc(relationship_col)
                            if rel_idx != group_idx + 1:
                                relationship_data = df_clean[relationship_col].copy()
                                if relationship_col != "Relationship":
                                    df_clean = df_clean.drop(columns=[relationship_col])
                                else:
                                    df_clean = df_clean.drop(columns=["Relationship"])
                                group_idx = df_clean.columns.get_loc(group_number_col)
                                df_clean.insert(
                                    group_idx + 1, "Relationship", relationship_data
                                )

                    df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
                    _apply_imagen_excel_sheet_styling(writer, sheet_name, df_clean)

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/reset_reallocation", methods=["POST"])
def reset_reallocation():
    global reallocation_consolidate_data, reallocation_blank_data, reallocation_consolidate_filename, reallocation_blank_filename, reallocation_result, reallocation_output, reallocation_merged_data, reallocation_available_remarks, reallocation_selected_remarks, reallocation_available_agents, reallocation_selected_agents

    try:
        reallocation_consolidate_data = None
        reallocation_blank_data = None
        reallocation_consolidate_filename = None
        reallocation_blank_filename = None
        reallocation_result = "🔄 Reallocation tool reset successfully! All files and data have been cleared."
        reallocation_output = ""
        reallocation_merged_data = None
        reallocation_available_remarks = []
        reallocation_selected_remarks = []
        reallocation_available_agents = []
        reallocation_selected_agents = []

        return redirect("/comparison?tab=reallocation")

    except Exception as e:
        reallocation_result = f"❌ Error resetting reallocation tool: {str(e)}"
        return redirect("/comparison?tab=reallocation")


# =============================
# EV Allocation report
# =============================


# Regex for characters Excel/openpyxl rejects in cell values (control chars). Must match openpyxl's ILLEGAL_CHARACTERS_RE.
_EV_ALLOCATION_ILLEGAL_CHARS_RE = re.compile(r"[\000-\010]|[\013-\014]|[\016-\037]")


def _ev_allocation_sanitize_cell(value):
    """Remove control characters that cause openpyxl IllegalCharacterError (value cannot be used in worksheets).
    Whole numbers read as float (common for Excel Policy ID / member id columns) are stringified without a trailing '.0'."""
    if value is None:
        return ""
    if isinstance(value, bool):
        s = str(value)
    elif isinstance(value, Integral):
        s = str(int(value))
    elif isinstance(value, Real):
        fv = float(value)
        if pd.isna(fv):
            return ""
        s = str(int(fv)) if fv.is_integer() else str(fv).strip()
    else:
        s = str(value).strip()
        # Already string but looks like a whole float, e.g. "12345.0" from a prior conversion
        if re.fullmatch(r"-?\d+\.0+", s):
            s = s.split(".", 1)[0]
    return _EV_ALLOCATION_ILLEGAL_CHARS_RE.sub("", s)


def _ev_allocation_format_date_mmddyyyy(value):
    """Format a date/datetime value as MM/DD/YYYY for output (e.g. Appointment column). Returns "" for empty/invalid."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    if not s:
        return ""
    try:
        dt = pd.to_datetime(value)
        return dt.strftime("%m/%d/%Y")
    except Exception:
        return _ev_allocation_sanitize_cell(value)


def _ev_allocation_classify_insurance(ins_lower):
    """Classify an insurance name as 'MCD', 'Commercial', or None (unknown).
    First tries exact match, then checks if the input contains any MCD/Commercial entry
    or if any entry contains the input."""
    if not ins_lower:
        return None
    # Exact match first
    if ins_lower in EV_ALLOCATION_MCD_INSURANCE_LIST:
        return "MCD"
    if ins_lower in EV_ALLOCATION_COMMERCIAL_INSURANCE_LIST:
        return "Commercial"
    # Partial match: check if any MCD entry is contained in the input or vice versa
    for mcd_name in EV_ALLOCATION_MCD_INSURANCE_LIST:
        if mcd_name in ins_lower or ins_lower in mcd_name:
            return "MCD"
    for comm_name in EV_ALLOCATION_COMMERCIAL_INSURANCE_LIST:
        if comm_name in ins_lower or ins_lower in comm_name:
            return "Commercial"
    return None


def _ev_allocation_get_format_key(filename):
    """Return format_key if filename matches any EV_ALLOCATION_FILENAME_RULES (contains check)."""
    if not filename:
        return None
    # Normalize: lowercase and treat underscores as spaces (secure_filename replaces spaces with _)
    fname_lower = filename.lower().replace("_", " ")
    for rule in EV_ALLOCATION_FILENAME_RULES:
        contains = (rule.get("contains") or "").strip().lower()
        if contains and contains in fname_lower:
            return rule.get("format_key")
    return None


def _ev_allocation_normalize_col_name(name):
    """Normalize column name for flexible matching: strip, lower, collapse spaces/underscores/Unicode space, then option without spaces."""
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return "", ""
    s = str(name).strip().lower()
    s = s.replace("_", " ")
    s = s.replace("\u00a0", " ")  # non-breaking space
    s = re.sub(r"[\s\u00a0]+", " ", s)  # collapse any whitespace including nbsp
    s_collapse = re.sub(r"\s+", " ", s)
    s_no_space = s_collapse.replace(" ", "")
    return s_collapse, s_no_space


def _ev_allocation_get_cell(row_series, input_col_name):
    """Get cell value from row, matching column by name (case-insensitive, flexible spaces). Tries alternates for known columns like Office Name."""
    # Direct and normalized match
    if input_col_name in row_series.index:
        return row_series[input_col_name]
    want_collapse, want_no_space = _ev_allocation_normalize_col_name(input_col_name)
    for c in row_series.index:
        col_collapse, col_no_space = _ev_allocation_normalize_col_name(c)
        if col_collapse == want_collapse or col_no_space == want_no_space:
            return row_series[c]
    # Fallback: try alternate names for common columns (e.g. "Office Name" in SL Evening files)
    alternates = {
        "office name": ["OfficeName", "Office  Name", "Office Name ", " Office Name"],
    }
    key = want_collapse or want_no_space
    for alt in alternates.get(key, []):
        if alt in row_series.index:
            return row_series[alt]
        alt_c, alt_ns = _ev_allocation_normalize_col_name(alt)
        for c in row_series.index:
            col_collapse, col_no_space = _ev_allocation_normalize_col_name(c)
            if col_collapse == alt_c or col_no_space == alt_ns:
                return row_series[c]
    # Last resort for "office name": column that contains both "office" and "name"
    if key == "office name" or key == "officename":
        for c in row_series.index:
            col_collapse, _ = _ev_allocation_normalize_col_name(c)
            if "office" in col_collapse and "name" in col_collapse:
                return row_series[c]
    return None


def _ev_allocation_patients_name_ensure_comma(value):
    """EV output 'Patients Name': use 'Last, First' when there is no comma; single token unchanged."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    if not s or s.lower() == "nan":
        return ""
    if "," in s:
        return _ev_allocation_sanitize_cell(s)
    parts = s.split()
    if len(parts) < 2:
        return _ev_allocation_sanitize_cell(s)
    last_first = " ".join(parts[:-1]) + ", " + parts[-1]
    return _ev_allocation_sanitize_cell(last_first)


def _ev_allocation_map_row(row_series, mapping, output_columns):
    """Map one row (Series) to output columns using mapping.
    spec may be: str (one column), tuple[str,...] (coalesce: first non-empty column),
    or list[str,...] (combine columns: comma-join Patients Name and Subscriber Name, else space-join).
    """
    out = {}
    for out_col in output_columns:
        spec = mapping.get(out_col)
        if spec is None:
            out[out_col] = ""
            continue
        if isinstance(spec, str):
            val = _ev_allocation_get_cell(row_series, spec)
            raw = "" if (val is None or pd.isna(val)) else str(val).strip()
            out[out_col] = _ev_allocation_sanitize_cell(raw)
            continue
        # Tuple of column names = either/or: use first column with a non-empty value
        if isinstance(spec, tuple) and spec and all(isinstance(x, str) for x in spec):
            chosen = ""
            for c in spec:
                v = _ev_allocation_get_cell(row_series, c)
                if v is not None and not pd.isna(v) and str(v).strip():
                    chosen = str(v).strip()
                    break
            out[out_col] = _ev_allocation_sanitize_cell(chosen)
            continue
        if isinstance(spec, list):
            parts = []
            for c in spec:
                v = _ev_allocation_get_cell(row_series, c)
                if v is not None and not pd.isna(v) and str(v).strip():
                    parts.append(_ev_allocation_sanitize_cell(str(v).strip()))
            # Last, First from separate columns (comma between parts)
            if out_col in ("Patients Name", "Subscriber Name"):
                out[out_col] = ", ".join(parts)
            else:
                out[out_col] = " ".join(parts)
            continue
        out[out_col] = ""
    return out


@app.route("/upload_ev_allocation", methods=["POST"])
def upload_ev_allocation():
    """Accept multiple Excel files and store them by filename for EV Allocation report."""
    global ev_allocation_files, ev_allocation_result, ev_allocation_output, ev_allocation_output_filename

    try:
        files = request.files.getlist("files")
        if not files or all(not f or f.filename == "" for f in files):
            ev_allocation_result = (
                "❌ No files selected. Please select at least one CSV or Excel file."
            )
            return redirect("/comparison?tab=evallocation")

        ev_allocation_result = None
        ev_allocation_output = None
        ev_allocation_output_filename = ""

        for f in files:
            if not f or f.filename == "":
                continue
            name = secure_filename(f.filename)
            lower = name.lower()
            if not (
                lower.endswith(".xlsx")
                or lower.endswith(".xls")
                or lower.endswith(".csv")
            ):
                continue
            f.seek(0)

            if lower.endswith(".csv"):
                try:
                    f.seek(0)
                    df = pd.read_csv(f, encoding="utf-8", on_bad_lines="skip")
                except UnicodeDecodeError:
                    f.seek(0)
                    df = pd.read_csv(f, encoding="latin-1", on_bad_lines="skip")
                except Exception as csv_err:
                    ev_allocation_result = f"❌ Error reading CSV {name}: {csv_err}"
                    return redirect("/comparison?tab=evallocation")
                df = df.copy()
                df.columns = df.columns.astype(str)
                df_cleaned = df.loc[
                    :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
                ]
                ev_allocation_files[name] = {
                    "data": {"Sheet1": df_cleaned},
                    "filename": f.filename,
                }
                continue

            tmp_path = os.path.join("/tmp", name)
            f.save(tmp_path)
            try:
                xls = pd.ExcelFile(tmp_path)
                cleaned = {}
                for sheet_name in xls.sheet_names:
                    df = pd.read_excel(xls, sheet_name=sheet_name)
                    df = df.copy()
                    df.columns = df.columns.astype(str)
                    df_cleaned = df.loc[
                        :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
                    ]
                    cleaned[sheet_name] = df_cleaned
                ev_allocation_files[name] = {"data": cleaned, "filename": f.filename}
            finally:
                if os.path.exists(tmp_path):
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass

        if not ev_allocation_files:
            ev_allocation_result = "❌ No valid CSV or Excel files were uploaded."
            return redirect("/comparison?tab=evallocation")

        ev_allocation_result = (
            f"✅ Uploaded {len(ev_allocation_files)} file(s): "
            + ", ".join(ev_allocation_files.keys())
        )
        return redirect("/comparison?tab=evallocation")
    except Exception as e:
        ev_allocation_result = f"❌ Error uploading files: {str(e)}"
        return redirect("/comparison?tab=evallocation")


@app.route("/process_ev_allocation", methods=["POST"])
def process_ev_allocation():
    """Generate EV Allocation output: identify each file by filename rules, map columns, produce one Excel."""
    global ev_allocation_files, ev_allocation_result, ev_allocation_output, ev_allocation_output_filename

    try:
        if not ev_allocation_files:
            ev_allocation_result = "❌ Please upload at least one file in Step 1 first."
            return redirect("/comparison?tab=evallocation")

        if not EV_ALLOCATION_FILENAME_RULES or not EV_ALLOCATION_COLUMN_MAPPING:
            ev_allocation_result = (
                "📋 <strong>EV Allocation report</strong><br><br>"
                "File identification and column mapping are not configured yet. "
                "In the code, add:<br>"
                '• <strong>EV_ALLOCATION_FILENAME_RULES</strong>: list of {contains: "substring", format_key: "key"} so files are identified by filename.<br>'
                "• <strong>EV_ALLOCATION_COLUMN_MAPPING</strong>: dict of format_key → {output column: input column, [cols] to combine, or (cols) for first non-empty} to map each file to the output columns.<br><br>"
                "Output columns are fixed (Software, Office/Doctor Name, Practice ID, …). "
                f"You have <strong>{len(ev_allocation_files)}</strong> file(s) uploaded: "
                + ", ".join(ev_allocation_files.keys())
            )
            ev_allocation_output = None
            ev_allocation_output_filename = "ev_allocation_report.xlsx"
            return redirect("/comparison?tab=evallocation")

        all_rows = []
        files_processed = []
        files_skipped = []

        for fname, finfo in ev_allocation_files.items():
            format_key = _ev_allocation_get_format_key(fname)
            if not format_key:
                files_skipped.append(fname)
                continue
            mapping = EV_ALLOCATION_COLUMN_MAPPING.get(format_key)
            if not mapping:
                files_skipped.append(
                    fname + " (no mapping for key «" + str(format_key) + "»)"
                )
                continue

            # SL Medicaid only: find "Office Name: <office_name>" in Pats First Name, extract office_name and put in Location/EntityCode; carry until next "Office Name: ..." row
            current_location_entity = ""
            office_name_re = re.compile(r"Office Name:\s*(.+)", re.IGNORECASE)

            for sheet_name, df in finfo["data"].items():
                if df.empty:
                    continue
                for idx in range(len(df)):
                    row_series = df.iloc[idx]
                    mapped = _ev_allocation_map_row(
                        row_series, mapping, EV_ALLOCATION_OUTPUT_COLUMNS
                    )
                    if format_key == "sl_medicaid":
                        pats_first = _ev_allocation_get_cell(
                            row_series, "Pats First Name"
                        )
                        first_str = (
                            ""
                            if pats_first is None or pd.isna(pats_first)
                            else str(pats_first).strip()
                        )
                        match = office_name_re.search(first_str)
                        if match:
                            current_location_entity = match.group(1).strip()
                            mapped["Location/EntityCode"] = (
                                _ev_allocation_sanitize_cell(current_location_entity)
                            )
                            pats_last = _ev_allocation_get_cell(
                                row_series, "Pats Last Name"
                            )
                            last_str = (
                                ""
                                if pats_last is None or pd.isna(pats_last)
                                else str(pats_last).strip()
                            )
                            mapped["Patients Name"] = _ev_allocation_sanitize_cell(
                                last_str
                            )
                        else:
                            mapped["Location/EntityCode"] = (
                                _ev_allocation_sanitize_cell(current_location_entity)
                            )
                        mapped["Office/Doctor Name"] = mapped["Location/EntityCode"]
                    if format_key == "erickson":
                        mapped["Office/Doctor Name"] = "Dr. Erickson"
                        mapped["Software"] = "Edge"
                        mapped["Source"] = "Evening"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        ins_val = _ev_allocation_get_cell(
                            row_series, "Insurance Company Name"
                        )
                        ins_lower = (
                            ""
                            if ins_val is None or pd.isna(ins_val)
                            else str(ins_val).strip().lower()
                        )
                        ins_class = _ev_allocation_classify_insurance(ins_lower)
                        mapped["Reference"] = ins_class if ins_class else "Commercial"
                    if format_key == "hoang_viva_smiles":
                        mapped["Office/Doctor Name"] = "Dr. Hoang Viva Smiles"
                        mapped["Software"] = "Dolphin"
                        mapped["Source"] = "Evening"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        ins_val = _ev_allocation_get_cell(
                            row_series, "Insurance Company Billing Center Name"
                        )
                        ins_lower = (
                            ""
                            if ins_val is None or pd.isna(ins_val)
                            else str(ins_val).strip().lower()
                        )
                        if ins_lower == "denti-cal":
                            mapped["Reference"] = "MCD"
                        else:
                            mapped["Reference"] = "Commercial"
                    if format_key == "hoang_ismiles":
                        mapped["Office/Doctor Name"] = "Dr. Hoang Ismiles"
                        mapped["Software"] = "Dolphin"
                        mapped["Source"] = "Evening"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        ins_val = _ev_allocation_get_cell(
                            row_series, "Insurance Company Billing Center Name"
                        )
                        ins_lower = (
                            ""
                            if ins_val is None or pd.isna(ins_val)
                            else str(ins_val).strip().lower()
                        )
                        if ins_lower == "denti-cal":
                            mapped["Reference"] = "MCD"
                        else:
                            mapped["Reference"] = "Commercial"
                    if format_key == "kates":
                        mapped["Office/Doctor Name"] = "Dr. Kates"
                        mapped["Software"] = "Greyfinch"
                        mapped["Source"] = "Evening"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        ins_val = _ev_allocation_get_cell(row_series, "Payor")
                        ins_lower = (
                            ""
                            if ins_val is None or pd.isna(ins_val)
                            else str(ins_val).strip().lower()
                        )
                        ins_class = _ev_allocation_classify_insurance(ins_lower)
                        mapped["Reference"] = ins_class if ins_class else "Commercial"
                    if format_key == "montefiore":
                        mapped["Office/Doctor Name"] = "Montefiore"
                        mapped["Software"] = "Dolphin"
                        mapped["Source"] = "Evening"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        billing_center = _ev_allocation_get_cell(
                            row_series, "Insurance Company Billing Center Name"
                        )
                        bc = ""
                        if billing_center is not None and not pd.isna(billing_center):
                            bc = str(billing_center).strip().lower()
                        ins_class = _ev_allocation_classify_insurance(bc)
                        if ins_class:
                            mapped["Reference"] = ins_class
                        elif bc in ("aetna hmo", "aetna dhmo"):
                            mapped["Reference"] = "Commercial"
                        else:
                            mapped["Reference"] = "Commercial"
                    if format_key == "sl_medicaid":
                        mapped["Software"] = "Smilelink"
                        mapped["Source"] = "Morning"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        ins_val = _ev_allocation_get_cell(row_series, "Carrier Name")
                        ins_lower = (
                            ""
                            if ins_val is None or pd.isna(ins_val)
                            else str(ins_val).strip().lower()
                        )
                        ins_class = _ev_allocation_classify_insurance(ins_lower)
                        mapped["Reference"] = ins_class if ins_class else "Commercial"
                    if format_key == "ortho":
                        entity_code_val = _ev_allocation_get_cell(
                            row_series, "Entity Code"
                        )
                        ec = (
                            ""
                            if entity_code_val is None or pd.isna(entity_code_val)
                            else str(entity_code_val).strip().upper()
                        )
                        if ec == "FREDORMD":
                            mapped["Office/Doctor Name"] = "Dr. Mansman"
                        elif ec in ("SYRACUSE", "NTHSYRNY"):
                            mapped["Office/Doctor Name"] = "Dr. Susan Park"
                        else:
                            mapped["Office/Doctor Name"] = ""
                        mapped["Software"] = "OrthoTrack"
                        mapped["Source"] = "Morning"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                        ins_val = _ev_allocation_get_cell(row_series, "Carrier")
                        ins_lower = (
                            ""
                            if ins_val is None or pd.isna(ins_val)
                            else str(ins_val).strip().lower()
                        )
                        ins_class = _ev_allocation_classify_insurance(ins_lower)
                        mapped["Reference"] = ins_class if ins_class else "Commercial"
                    if format_key == "sl_evening":
                        mapped["Software"] = "Smilelink"
                        mapped["Source"] = "Evening"
                        office_name_val = _ev_allocation_get_cell(
                            row_series, "Office Name"
                        )
                        mapped["Office/Doctor Name"] = _ev_allocation_sanitize_cell(
                            office_name_val
                        )
                        billing_center = _ev_allocation_get_cell(
                            row_series, "Insurance Company Billing Center Name"
                        )
                        billing_center_lower = (
                            ""
                            if billing_center is None or pd.isna(billing_center)
                            else str(billing_center).strip().lower()
                        )
                        carrier_name = _ev_allocation_get_cell(
                            row_series, "Carrier Name"
                        )
                        carrier_str = (
                            ""
                            if carrier_name is None or pd.isna(carrier_name)
                            else str(carrier_name).strip()
                        )
                        carrier_lower = carrier_str.lower()
                        bc_class = _ev_allocation_classify_insurance(
                            billing_center_lower
                        )
                        carrier_class = _ev_allocation_classify_insurance(carrier_lower)
                        if bc_class == "MCD":
                            mapped["Reference"] = "MCD"
                        elif carrier_class == "Commercial":
                            mapped["Reference"] = "Commercial"
                        elif bc_class == "Commercial":
                            mapped["Reference"] = "Commercial"
                        elif carrier_class == "MCD":
                            mapped["Reference"] = "MCD"
                        else:
                            mapped["Reference"] = "Commercial"
                        mapped["Received Date"] = datetime.now().strftime("%m/%d/%Y")
                    # Department and Practice ID from (Office/Doctor Name, Reference) lookup (all formats)
                    office_doc = (mapped.get("Office/Doctor Name") or "").strip()
                    ref = (mapped.get("Reference") or "").strip()
                    lookup_key = (office_doc.upper(), ref.upper())
                    for (od, r), (
                        dept,
                        pid,
                    ) in EV_ALLOCATION_DEPARTMENT_PRACTICE_LOOKUP.items():
                        if (od.upper(), r.upper()) == lookup_key:
                            mapped["Department"] = dept
                            mapped["Practice ID"] = pid
                            break
                    mapped["Patients Name"] = _ev_allocation_patients_name_ensure_comma(
                        mapped.get("Patients Name")
                    )
                    mapped["Appointment"] = _ev_allocation_format_date_mmddyyyy(
                        mapped.get("Appointment")
                    )
                    mapped["DOB"] = _ev_allocation_format_date_mmddyyyy(
                        mapped.get("DOB")
                    )
                    mapped["Subscriber DOB"] = _ev_allocation_format_date_mmddyyyy(
                        mapped.get("Subscriber DOB")
                    )
                    # Skip rows with empty Patients Name for sl_medicaid
                    if format_key == "sl_medicaid":
                        patients_name_val = (mapped.get("Patients Name") or "").strip()
                        if not patients_name_val:
                            continue
                    all_rows.append(mapped)
            files_processed.append(fname)

        if not all_rows:
            ev_allocation_result = (
                "❌ No rows produced. Either no file matched the filename rules, or mapping keys did not match. "
                + (
                    "Skipped: " + ", ".join(files_skipped)
                    if files_skipped
                    else "All files were processed but had no data."
                )
            )
            ev_allocation_output = None
            return redirect("/comparison?tab=evallocation")

        result_full = pd.DataFrame(all_rows).fillna("")
        result_df = result_full.reindex(
            columns=EV_ALLOCATION_OUTPUT_COLUMNS, fill_value=""
        )
        for c in result_df.columns:
            result_df[c] = result_df[c].astype(str).apply(_ev_allocation_sanitize_cell)

        # Internal Reference (MCD/Commercial) drives Department lookup and routing; not in EV_ALLOCATION_OUTPUT_COLUMNS
        if "Reference" in result_full.columns:
            ref_for_mask = (
                result_full["Reference"]
                .astype(str)
                .apply(_ev_allocation_sanitize_cell)
                .str.strip()
                .str.upper()
            )
        else:
            ref_for_mask = pd.Series([""] * len(result_df), index=result_df.index)

        # "Not to work" sheet: SHAWNEE in Location/EntityCode, or Montefiore with blank Insurance, or Dr. Kates with Commercial Reference,
        # or Smilelink system with Office/Doctor Name not in allowed list
        shawnee_mask = (
            result_df["Location/EntityCode"].str.strip().str.upper() == "SHAWNEE"
        )
        montefiore_blank_insurance_mask = (
            result_df["Office/Doctor Name"].str.strip().str.upper() == "MONTEFIORE"
        ) & (result_df["Insurance"].str.strip() == "")
        kates_commercial_mask = (
            result_df["Office/Doctor Name"].str.strip().str.upper() == "DR. KATES"
        ) & (ref_for_mask == "COMMERCIAL")
        kates_excluded_insurance_mask = (
            result_df["Office/Doctor Name"].str.strip().str.upper() == "DR. KATES"
        ) & (
            result_df["Insurance"]
            .str.strip()
            .str.upper()
            .str.rstrip(".")
            .isin({"HUMANA", "ANTHEM"})
        )
        # Smilelink: only allow FREDPEDO, MUSGROVE, REISTERS in Office/Doctor Name (except SL Evening which keeps all)
        smilelink_allowed_offices = {"FREDPEDO", "MUSGROVE", "REISTERS"}
        smilelink_invalid_office_mask = (
            (result_df["Software"].str.strip().str.upper() == "SMILELINK")
            & (result_df["Source"].str.strip().str.upper() != "EVENING")
            & (
                ~result_df["Office/Doctor Name"]
                .str.strip()
                .str.upper()
                .isin(smilelink_allowed_offices)
            )
        )
        # Hoang Viva Smiles / Hoang Ismiles: Commercial Reference goes to Not to work
        hoang_commercial_mask = (
            result_df["Office/Doctor Name"]
            .str.strip()
            .str.upper()
            .isin({"DR. HOANG VIVA SMILES", "DR. HOANG ISMILES"})
        ) & (ref_for_mask == "COMMERCIAL")
        # Dr. Hoang Ismiles: Humana or Anthem insurance goes to Not to work
        hoang_ismiles_excluded_insurance = (
            result_df["Office/Doctor Name"].str.strip().str.upper()
            == "DR. HOANG ISMILES"
        ) & (result_df["Insurance"].str.strip().str.upper().isin({"HUMANA", "ANTHEM"}))
        not_to_work_mask = (
            shawnee_mask
            | montefiore_blank_insurance_mask
            | kates_commercial_mask
            | kates_excluded_insurance_mask
            | smilelink_invalid_office_mask
            | hoang_commercial_mask
            | hoang_ismiles_excluded_insurance
        )
        # Mark Dr. Kates Humana/Anthem rows as Commercial before moving to Not to work (internal Reference only)
        if "Reference" in result_full.columns:
            result_full.loc[kates_excluded_insurance_mask, "Reference"] = "Commercial"
        not_to_work_df = result_df[not_to_work_mask]
        ev_allocation_df = result_df[~not_to_work_mask]
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            ev_allocation_df.to_excel(writer, index=False, sheet_name="EVAllocation")
            _apply_imagen_excel_sheet_styling(writer, "EVAllocation", ev_allocation_df)
            not_to_work_df.to_excel(writer, index=False, sheet_name="Not to work")
            _apply_imagen_excel_sheet_styling(writer, "Not to work", not_to_work_df)
        buf.seek(0)
        ev_allocation_output = buf.getvalue()
        ev_allocation_output_filename = "ev_allocation_report.xlsx"
        ev_allocation_result = (
            f"✅ Generated <strong>{len(all_rows)}</strong> row(s) from "
            + ", ".join(files_processed)
            + ". "
            + (
                "Skipped (no rule match or mapping): " + ", ".join(files_skipped) + "."
                if files_skipped
                else "All uploaded files were used."
            )
        )
        return redirect("/comparison?tab=evallocation")
    except Exception as e:
        ev_allocation_result = f"❌ Error generating report: {str(e)}"
        ev_allocation_output = None
        return redirect("/comparison?tab=evallocation")


@app.route("/download_ev_allocation", methods=["POST"])
def download_ev_allocation():
    """Send the generated EV Allocation output file if available."""
    if ev_allocation_output is None:
        return jsonify({"error": "No output file to download. Generate the report first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"EV Allocation Report {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    return send_file(
        io.BytesIO(ev_allocation_output),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/reset_ev_allocation", methods=["POST"])
def reset_ev_allocation():
    """Clear all EV Allocation uploaded files and output."""
    global ev_allocation_files, ev_allocation_result, ev_allocation_output, ev_allocation_output_filename

    try:
        ev_allocation_files = {}
        ev_allocation_result = None
        ev_allocation_output = None
        ev_allocation_output_filename = ""
        return redirect("/comparison?tab=evallocation")
    except Exception as e:
        ev_allocation_result = f"❌ Error resetting: {str(e)}"
        return redirect("/comparison?tab=evallocation")


# =============================
# Dental BV Report
# =============================


def _dental_bv_set_smilelink_when_office_sl(df):
    """When Office Name is SL (trimmed, case-insensitive), set Software to Smilelink."""

    def _col_ci(want_key):
        for c in df.columns:
            nk = re.sub(r"[\s_]+", "", str(c).strip().lower())
            if nk == want_key:
                return c
        return None

    if df is None or df.empty:
        return df
    office_col = _col_ci("officename")
    software_col = _col_ci("software")
    if office_col is None or software_col is None:
        return df
    mask = (
        df[office_col].fillna("").astype(str).str.strip().str.upper() == "SL"
    )
    if not mask.any():
        return df
    out = df.copy()
    out.loc[mask, software_col] = "Smilelink"
    return out


def _dental_bv_build_final_output():
    """Rebuild the final combined output from all step DataFrames."""
    global dental_bv_final_output
    frames = []
    for df in (dental_bv_step1_data, dental_bv_step2_data, dental_bv_step3_data):
        if df is not None and not df.empty:
            frames.append(df)
    if not frames:
        dental_bv_final_output = None
        return
    combined = pd.concat(frames, ignore_index=True)
    combined = combined.fillna("")
    if "Remark" in combined.columns:
        combined = combined[
            combined["Remark"].fillna("").astype(str).str.strip().str.lower() != "updated"
        ].copy()
    if "Insurance" in combined.columns:
        _ins_key = (
            combined["Insurance"].fillna("").astype(str).str.strip().str.lower()
        )
        combined = combined[~_ins_key.isin(DENTAL_BV_EXCLUDE_INSURANCE_NORMALIZED)].copy()
    if "Insurance" in combined.columns:
        combined["Insurance"] = combined["Insurance"].apply(format_insurance_name)
    combined = _dental_bv_set_smilelink_when_office_sl(combined)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        combined.to_excel(writer, index=False, sheet_name="Dental BV Report")
        _apply_imagen_excel_sheet_styling(writer, "Dental BV Report", combined)
    buf.seek(0)
    dental_bv_final_output = buf.getvalue()


def _dental_bv_format_date_mmddyyyy(val):
    """Format date-like values to MM/DD/YYYY string."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if not s or s.lower() in ("nan", "nat", "none"):
        return ""
    try:
        dt = pd.to_datetime(s)
        return dt.strftime("%m/%d/%Y")
    except Exception:
        return s


@app.route("/upload_dental_bv_step1", methods=["POST"])
def upload_dental_bv_step1():
    """Upload and process Dental BV Step 1 files (Stovall + Suri + Orandi)."""
    global dental_bv_step1_data, dental_bv_step1_output, dental_bv_result_step1

    try:
        files = request.files.getlist("files")
        if not files or all(f.filename == "" for f in files):
            dental_bv_result_step1 = "❌ No files selected."
            return redirect("/comparison?tab=dentalbv")

        all_frames = []
        files_processed = []
        files_rejected = []

        for f in files:
            if not f or f.filename == "":
                continue
            original_name = f.filename
            name_lower = original_name.lower()

            matched_rule = None
            for rule in DENTAL_BV_STEP1_FILE_RULES:
                if rule["contains"].lower() in name_lower:
                    matched_rule = rule
                    break

            if matched_rule is None:
                files_rejected.append(original_name)
                continue

            sheet_name = matched_rule["sheet"]

            try:
                f.seek(0)
                if original_name.lower().endswith(".csv"):
                    df = pd.read_csv(f)
                else:
                    engine = (
                        "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
                    )
                    all_sheets = pd.read_excel(f, sheet_name=None, engine=engine)
                    sheet_found = None
                    for sn in all_sheets:
                        if sn.strip().lower() == sheet_name.strip().lower():
                            sheet_found = sn
                            break
                    if sheet_found is None:
                        files_rejected.append(
                            f"{original_name} (sheet '{sheet_name}' not found)"
                        )
                        continue
                    df = all_sheets[sheet_found]

                df.columns = df.columns.astype(str)
                df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
                if df.empty:
                    files_rejected.append(f"{original_name} (empty sheet)")
                    continue

                # Orandi Step 1 file: ensure Patient Name is in "Last, First" style.
                if matched_rule["contains"].strip().lower() == "orandi":
                    patient_name_col = None
                    for c in df.columns:
                        if c.strip().lower().replace(" ", "") == "patientname":
                            patient_name_col = c
                            break
                    if patient_name_col is not None:
                        def _orandi_name_with_comma(v):
                            if pd.isna(v):
                                return ""
                            s = str(v).strip()
                            if not s or "," in s:
                                return s
                            parts = [p for p in s.split() if p]
                            if len(parts) < 2:
                                return s
                            return f"{parts[0]}, {' '.join(parts[1:])}"

                        df[patient_name_col] = df[patient_name_col].apply(
                            _orandi_name_with_comma
                        )
                    # Dr. Orandi uploads: force Department to BV for this file's rows.
                    df["Department"] = "BV"

                all_frames.append(df)
                files_processed.append(
                    f"{original_name} → sheet '{sheet_name}' ({len(df)} rows)"
                )
            except Exception as ex:
                files_rejected.append(f"{original_name} (error: {str(ex)})")

        if files_rejected and not files_processed:
            dental_bv_result_step1 = (
                "❌ No valid files processed. Only files with <strong>Stovall</strong>, <strong>Suri</strong>, or <strong>Orandi</strong> "
                "in the filename are allowed.<br>Rejected: " + ", ".join(files_rejected)
            )
            dental_bv_step1_data = None
            dental_bv_step1_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        if not all_frames:
            dental_bv_result_step1 = "❌ No data produced from uploaded files."
            dental_bv_step1_data = None
            dental_bv_step1_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        combined_df = pd.concat(all_frames, ignore_index=True)
        combined_df = combined_df.fillna("")

        date_cols = [
            c
            for c in combined_df.columns
            if c.strip().lower()
            in (
                "appointment",
                "dob",
                "subscriber dob",
                "next appt",
                "pats birth date",
            )
        ]
        for dc in date_cols:
            combined_df[dc] = combined_df[dc].apply(_dental_bv_format_date_mmddyyyy)

        # Step 1 rule: force Received date to today's date for all rows.
        today_mmddyyyy = datetime.now().strftime("%m/%d/%Y")
        received_date_col = None
        for c in combined_df.columns:
            c_norm = c.strip().lower().replace(" ", "")
            if c_norm == "receiveddate":
                received_date_col = c
                break
        if received_date_col is None:
            combined_df["Received date"] = today_mmddyyyy
        else:
            combined_df[received_date_col] = today_mmddyyyy

        # Step 1 rule: set Remark to workable for all rows.
        remark_col = None
        for c in combined_df.columns:
            c_norm = c.strip().lower().replace(" ", "")
            if c_norm == "remark":
                remark_col = c
                break
        if remark_col is None:
            combined_df["Remark"] = "Workable"
        else:
            combined_df[remark_col] = "Workable"

        if "Insurance" in combined_df.columns:
            combined_df["Insurance"] = combined_df["Insurance"].apply(
                format_insurance_name
            )

        remark_col_s1 = remark_col if remark_col is not None else "Remark"
        pre_filter_count = len(combined_df)
        if remark_col_s1:
            combined_df = combined_df[
                combined_df[remark_col_s1].fillna("").astype(str).str.strip().str.lower() != "updated"
            ].copy()
        updated_excluded_s1 = pre_filter_count - len(combined_df)

        combined_df = _dental_bv_set_smilelink_when_office_sl(combined_df)
        dental_bv_step1_data = combined_df

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            combined_df.to_excel(writer, index=False, sheet_name="Step1")
            _apply_imagen_excel_sheet_styling(writer, "Step1", combined_df)
        buf.seek(0)
        dental_bv_step1_output = buf.getvalue()

        _dental_bv_build_final_output()

        msg = (
            f"✅ Step 1 processed <strong>{len(combined_df)}</strong> row(s) from "
            + ", ".join(files_processed)
            + "."
        )
        if updated_excluded_s1 > 0:
            msg += f"<br>🚫 Excluded <strong>{updated_excluded_s1}</strong> row(s) with 'updated' remark."
        if files_rejected:
            msg += "<br>⚠️ Rejected: " + ", ".join(files_rejected)
        dental_bv_result_step1 = msg
        return redirect("/comparison?tab=dentalbv")
    except Exception as e:
        dental_bv_result_step1 = f"❌ Error processing Step 1: {str(e)}"
        dental_bv_step1_data = None
        dental_bv_step1_output = None
        return redirect("/comparison?tab=dentalbv")


@app.route("/upload_dental_bv_step2", methods=["POST"])
def upload_dental_bv_step2():
    """Upload and process Dental BV Step 2 files (Today vs Previous Day comparison)."""
    global dental_bv_step2_data, dental_bv_step2_output, dental_bv_result_step2

    try:
        files = request.files.getlist("files")
        if not files or all(f.filename == "" for f in files):
            dental_bv_result_step2 = "❌ No files selected."
            return redirect("/comparison?tab=dentalbv")

        today_df = None
        previous_df = None
        yesterday_df = None
        files_rejected = []

        for f in files:
            if not f or f.filename == "":
                continue
            original_name = f.filename
            name_lower = original_name.lower()

            matched_role = None
            for rule in DENTAL_BV_STEP2_FILE_RULES:
                if rule["contains"].lower() in name_lower:
                    matched_role = rule["role"]
                    break

            if matched_role is None:
                files_rejected.append(original_name)
                continue

            try:
                f.seek(0)
                if original_name.lower().endswith(".csv"):
                    df = pd.read_csv(f)
                else:
                    engine = (
                        "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
                    )
                    all_sheets = pd.read_excel(f, sheet_name=None, engine=engine)
                    first_sheet = list(all_sheets.keys())[0]
                    df = all_sheets[first_sheet]

                df.columns = df.columns.astype(str)
                df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]

                if matched_role == "today":
                    today_df = df
                elif matched_role == "previous":
                    previous_df = df
                elif matched_role == "yesterday":
                    yesterday_df = df
            except Exception as ex:
                files_rejected.append(f"{original_name} (error: {str(ex)})")

        if today_df is None:
            dental_bv_result_step2 = (
                "❌ Missing <strong>Today</strong> file. Upload a file with 'Today' in the filename."
                + (
                    "<br>⚠️ Rejected: " + ", ".join(files_rejected)
                    if files_rejected
                    else ""
                )
            )
            dental_bv_step2_data = None
            dental_bv_step2_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        if previous_df is None:
            dental_bv_result_step2 = (
                "❌ Missing <strong>Previous Day</strong> file. Upload a file with 'Previous Day' in the filename."
                + (
                    "<br>⚠️ Rejected: " + ", ".join(files_rejected)
                    if files_rejected
                    else ""
                )
            )
            dental_bv_step2_data = None
            dental_bv_step2_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        compare_cols = DENTAL_BV_STEP2_COMPARE_COLUMNS

        missing_today = [c for c in compare_cols if c not in today_df.columns]
        missing_prev = [c for c in compare_cols if c not in previous_df.columns]
        if missing_today:
            dental_bv_result_step2 = f"❌ Today file is missing comparison columns: {', '.join(missing_today)}"
            dental_bv_step2_data = None
            dental_bv_step2_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")
        if missing_prev:
            dental_bv_result_step2 = f"❌ Previous Day file is missing comparison columns: {', '.join(missing_prev)}"
            dental_bv_step2_data = None
            dental_bv_step2_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        today_compare = (
            today_df[compare_cols]
            .fillna("")
            .astype(str)
            .apply(lambda x: x.str.strip().str.lower())
        )
        previous_compare = (
            previous_df[compare_cols]
            .fillna("")
            .astype(str)
            .apply(lambda x: x.str.strip().str.lower())
        )

        today_keys = today_compare.apply(tuple, axis=1)
        previous_keys_set = set(previous_compare.apply(tuple, axis=1))

        not_matched_mask = ~today_keys.isin(previous_keys_set)
        new_rows_df = today_df[not_matched_mask].copy()

        total_today = len(today_df)
        matched_count = total_today - len(new_rows_df)
        today_mmddyyyy = datetime.now().strftime("%m/%d/%Y")

        mapped_rows = []
        for _, row in new_rows_df.iterrows():
            mapped = {col: "" for col in DENTAL_BV_OUTPUT_COLUMNS}
            for input_col, output_col in DENTAL_BV_STEP2_COLUMN_MAPPING.items():
                val = row.get(input_col, "")
                if pd.isna(val):
                    val = ""
                mapped[output_col] = str(val).strip()
            # For Today-vs-Previous merge rows, move Entity Code-derived value to Location and set Office Name to SL.
            mapped["Location"] = mapped.get("Office Name", "")
            mapped["Office Name"] = "SL"
            mapped["Department"] = "BV"
            mapped["Source"] = "ORS"
            # Today-vs-Previous Day merged rows always use Smilelink software source.
            mapped["Software"] = "Smilelink"
            mapped["DOB"] = _dental_bv_format_date_mmddyyyy(mapped.get("DOB"))
            mapped["Appointment"] = _dental_bv_format_date_mmddyyyy(
                mapped.get("Appointment")
            )
            # Today-vs-Previous merged rows should use today's received date.
            mapped["Received date"] = today_mmddyyyy
            mapped_rows.append(mapped)

        # Process Yesterday file: include rows where Remark != "updated"
        # Yesterday file may already have output column names, so map directly
        yesterday_mapped_rows = []
        yesterday_total = 0
        yesterday_excluded = 0
        if yesterday_df is not None:
            yesterday_total = len(yesterday_df)
            output_cols_lower = {c.strip().lower(): c for c in DENTAL_BV_OUTPUT_COLUMNS}
            input_map_lower = {
                k.strip().lower(): v for k, v in DENTAL_BV_STEP2_COLUMN_MAPPING.items()
            }
            yesterday_col_map = {}
            for src_col in yesterday_df.columns:
                src_lower = src_col.strip().lower()
                if src_lower in output_cols_lower:
                    yesterday_col_map[src_col] = output_cols_lower[src_lower]
                elif _dental_bv_norm_col_key(src_col) in DENTAL_BV_OUTPUT_COL_ALIASES:
                    yesterday_col_map[src_col] = DENTAL_BV_OUTPUT_COL_ALIASES[
                        _dental_bv_norm_col_key(src_col)
                    ]
                elif src_lower in input_map_lower:
                    yesterday_col_map[src_col] = input_map_lower[src_lower]

            remark_col = None
            for c in yesterday_df.columns:
                if c.strip().lower() == "remark":
                    remark_col = c
                    break

            for _, row in yesterday_df.iterrows():
                if remark_col is not None:
                    remark_val = str(row.get(remark_col, "")).strip().lower()
                    if remark_val == "updated":
                        yesterday_excluded += 1
                        continue
                mapped = {col: "" for col in DENTAL_BV_OUTPUT_COLUMNS}
                for src_col, out_col in yesterday_col_map.items():
                    val = row.get(src_col, "")
                    if pd.isna(val):
                        val = ""
                    mapped[out_col] = str(val).strip()
                mapped["DOB"] = _dental_bv_format_date_mmddyyyy(mapped.get("DOB"))
                mapped["Appointment"] = _dental_bv_format_date_mmddyyyy(
                    mapped.get("Appointment")
                )
                mapped["Subscriber DOB"] = _dental_bv_format_date_mmddyyyy(
                    mapped.get("Subscriber DOB")
                )
                yesterday_mapped_rows.append(mapped)

        all_step2_rows = mapped_rows + yesterday_mapped_rows

        if not all_step2_rows:
            dental_bv_result_step2 = (
                f"⚠️ No rows to output. Today: {total_today} rows all matched Previous Day."
                + (
                    f" Yesterday: {yesterday_total} rows all had 'updated' remark."
                    if yesterday_df is not None
                    else ""
                )
            )
            dental_bv_step2_data = None
            dental_bv_step2_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        result_df = pd.DataFrame(all_step2_rows, columns=DENTAL_BV_OUTPUT_COLUMNS)
        result_df = result_df.fillna("")
        if "Received date" in result_df.columns:
            result_df["Received date"] = result_df["Received date"].apply(
                _dental_bv_format_date_mmddyyyy
            )
        if "Remark" in result_df.columns:
            result_df["Remark"] = result_df["Remark"].fillna("").astype(str).str.strip()
            blank_remark_mask = result_df["Remark"] == ""
            result_df.loc[blank_remark_mask, "Remark"] = "Workable"
        result_df["Insurance"] = result_df["Insurance"].apply(format_insurance_name)

        pre_filter_s2 = len(result_df)
        if "Remark" in result_df.columns:
            result_df = result_df[
                result_df["Remark"].fillna("").astype(str).str.strip().str.lower() != "updated"
            ].copy()
        updated_excluded_s2 = pre_filter_s2 - len(result_df)

        result_df = _dental_bv_set_smilelink_when_office_sl(result_df)
        dental_bv_step2_data = result_df

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            result_df.to_excel(writer, index=False, sheet_name="Step2")
            _apply_imagen_excel_sheet_styling(writer, "Step2", result_df)
        buf.seek(0)
        dental_bv_step2_output = buf.getvalue()

        _dental_bv_build_final_output()

        msg = (
            f"✅ Step 2: Today had <strong>{total_today}</strong> rows, "
            f"<strong>{matched_count}</strong> matched Previous Day (excluded), "
            f"<strong>{len(mapped_rows)}</strong> new rows from Today."
        )
        if yesterday_df is not None:
            msg += (
                f"<br>Yesterday: <strong>{yesterday_total}</strong> rows, "
                f"<strong>{yesterday_excluded}</strong> with 'updated' remark (excluded), "
                f"<strong>{len(yesterday_mapped_rows)}</strong> rows added."
            )
        if updated_excluded_s2 > 0:
            msg += f"<br>🚫 Excluded <strong>{updated_excluded_s2}</strong> additional row(s) with 'updated' remark."
        msg += f"<br>Total Step 2 output: <strong>{len(result_df)}</strong> rows."
        if files_rejected:
            msg += "<br>⚠️ Rejected: " + ", ".join(files_rejected)
        dental_bv_result_step2 = msg
        return redirect("/comparison?tab=dentalbv")
    except Exception as e:
        dental_bv_result_step2 = f"❌ Error processing Step 2: {str(e)}"
        dental_bv_step2_data = None
        dental_bv_step2_output = None
        return redirect("/comparison?tab=dentalbv")


def _dental_bv_step3_norm_header(name):
    """Normalize column header for flexible matching (case, spaces, underscores, hyphens)."""
    return re.sub(r"[\s_\-]+", "", str(name).strip().lower())


def _dental_bv_step3_find_raw_name_columns(df):
    """Resolve PatsLastname / PatsFirstname columns despite spacing/casing variants."""
    last_keys = {"patslastname"}
    first_keys = {"patsfirstname"}
    last_col = None
    first_col = None
    for c in df.columns:
        nk = _dental_bv_step3_norm_header(c)
        if nk in last_keys:
            last_col = c
        elif nk in first_keys:
            first_col = c
    return last_col, first_col


def _dental_bv_step3_find_raw_insurance_col(df):
    """Raw Smilelink insurance column: 'Insurance' or 'Carrier Name' (normalized match)."""
    by_nk = {_dental_bv_step3_norm_header(c): c for c in df.columns}
    for nk in ("insurance", "carriername"):
        if nk in by_nk:
            return by_nk[nk]
    return None


def _dental_bv_step3_find_raw_policy_id_col(df):
    """Raw Smilelink policy column: Policy ID / Insurer ID / Pol Employee SSN variants."""
    by_nk = {_dental_bv_step3_norm_header(c): c for c in df.columns}
    for nk in ("policyid", "insurerid", "polemployeessnid", "polemployeessn"):
        if nk in by_nk:
            return by_nk[nk]
    return None


def _dental_bv_step3_patient_name_last_comma_first(row, last_col, first_col):
    """Build 'Last, First' from two raw columns (handles blanks / NaN)."""
    ln_raw = row.get(last_col, "") if last_col is not None else ""
    fn_raw = row.get(first_col, "") if first_col is not None else ""
    if pd.isna(ln_raw):
        ln_raw = ""
    if pd.isna(fn_raw):
        fn_raw = ""
    ln = str(ln_raw).strip()
    fn = str(fn_raw).strip()
    if ln and fn:
        return f"{ln}, {fn}"
    if ln:
        return ln
    return fn


def _dental_bv_step3_norm_patient_key(s):
    """Normalize patient name for lookup keys (comma spacing, collapse whitespace)."""
    try:
        x = str(s).strip().lower()
    except Exception:
        return ""
    x = re.sub(r"\s*,\s*", ", ", x)
    x = re.sub(r"\s+", " ", x).strip()
    return x


@app.route("/upload_dental_bv_step3", methods=["POST"])
def upload_dental_bv_step3():
    """Upload and process Dental BV Step 3 files (Raw Smilelink vs Smilelink Consolidated)."""
    global dental_bv_step3_data, dental_bv_step3_output, dental_bv_result_step3

    try:
        files = request.files.getlist("files")
        if not files or all(f.filename == "" for f in files):
            dental_bv_result_step3 = "❌ No files selected."
            return redirect("/comparison?tab=dentalbv")

        raw_df = None
        consolidated_df = None
        files_rejected = []

        for f in files:
            if not f or f.filename == "":
                continue
            original_name = f.filename
            name_lower = original_name.lower()

            matched_role = None
            matched_rule = None
            for rule in DENTAL_BV_STEP3_FILE_RULES:
                if rule["contains"].lower() in name_lower:
                    matched_role = rule["role"]
                    matched_rule = rule
                    break

            if matched_role is None:
                files_rejected.append(original_name)
                continue

            try:
                f.seek(0)
                if original_name.lower().endswith(".csv"):
                    df = pd.read_csv(f)
                    sheet_names_info = "CSV"
                else:
                    engine = (
                        "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
                    )
                    all_sheets = pd.read_excel(f, sheet_name=None, engine=engine)
                    sheet_names_info = list(all_sheets.keys())

                    target_sheet = matched_rule.get("sheet") if matched_rule else None
                    if target_sheet:
                        sheet_found = None
                        for sn in all_sheets:
                            if sn.strip().lower() == target_sheet.strip().lower():
                                sheet_found = sn
                                break
                        if sheet_found is None:
                            files_rejected.append(
                                f"{original_name} (sheet '{target_sheet}' not found, available: {sheet_names_info})"
                            )
                            continue
                        df = all_sheets[sheet_found]
                    else:
                        df = all_sheets[sheet_names_info[0]]

                df.columns = df.columns.astype(str)
                df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]

                if matched_role == "raw":
                    raw_df = df
                    raw_sheet_names = sheet_names_info
                elif matched_role == "consolidated":
                    consolidated_df = df
            except Exception as ex:
                files_rejected.append(f"{original_name} (error: {str(ex)})")

        if raw_df is None:
            dental_bv_result_step3 = (
                "❌ Missing <strong>Raw Smilelink</strong> file."
                + (
                    "<br>⚠️ Rejected: " + ", ".join(files_rejected)
                    if files_rejected
                    else ""
                )
            )
            dental_bv_step3_data = None
            dental_bv_step3_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        if consolidated_df is None:
            dental_bv_result_step3 = (
                "❌ Missing <strong>Smilelink Consolidated</strong> file."
                + (
                    "<br>⚠️ Rejected: " + ", ".join(files_rejected)
                    if files_rejected
                    else ""
                )
            )
            dental_bv_step3_data = None
            dental_bv_step3_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        # Build Patient Name from PatsLastname + ", " + PatsFirstname (flexible header matching).
        lastname_col, firstname_col = _dental_bv_step3_find_raw_name_columns(raw_df)

        if lastname_col is None or firstname_col is None:
            available_cols = ", ".join(raw_df.columns.tolist()[:30]) or "(none)"
            sheet_info = (
                str(raw_sheet_names) if "raw_sheet_names" in dir() else "unknown"
            )
            row_count = len(raw_df)
            preview = ""
            if row_count > 0:
                preview = "<br>First row preview: " + str(dict(raw_df.iloc[0]))[:500]
            dental_bv_result_step3 = (
                "❌ Raw Smilelink file is missing <strong>PatsLastname</strong> and/or "
                "<strong>PatsFirstname</strong> columns (spacing/casing variants are accepted, e.g. "
                "<em>Pats Last Name</em> / <em>Pats First Name</em>)."
                f"<br>Sheets: {sheet_info}"
                f"<br>Columns ({len(raw_df.columns)}): {available_cols}"
                f"<br>Rows: {row_count}"
                f"{preview}"
            )
            dental_bv_step3_data = None
            dental_bv_step3_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        raw_df["_PatientName"] = raw_df.apply(
            lambda r: _dental_bv_step3_patient_name_last_comma_first(
                r, lastname_col, firstname_col
            ),
            axis=1,
        )

        # Insurance / Policy ID on Raw (flexible headers; optional — missing uses "" for match key).
        raw_insurance_col = _dental_bv_step3_find_raw_insurance_col(raw_df)
        raw_policyid_col = _dental_bv_step3_find_raw_policy_id_col(raw_df)

        # Find matching columns in Consolidated file
        cons_patient_col = None
        cons_insurance_col = None
        cons_policyid_col = None
        cons_date_col = None
        for c in consolidated_df.columns:
            cl = c.strip().lower()
            if cl == "patient name":
                cons_patient_col = c
            elif cl == "insurance":
                cons_insurance_col = c
            elif cl == "policy id":
                cons_policyid_col = c
            elif cl == "date":
                cons_date_col = c

        missing_cons = []
        if cons_patient_col is None:
            missing_cons.append("Patient Name")
        if cons_insurance_col is None:
            missing_cons.append("Insurance")
        if cons_policyid_col is None:
            missing_cons.append("Policy ID")
        if cons_date_col is None:
            missing_cons.append("Date")
        if missing_cons:
            dental_bv_result_step3 = f"❌ Smilelink Consolidated file is missing columns: {', '.join(missing_cons)}"
            dental_bv_step3_data = None
            dental_bv_step3_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        # Build lookup from Consolidated: key=(patient_name, insurance, policy_id) -> date
        from datetime import datetime

        today_date = datetime.now()
        # Store full consolidated row + parsed date, keyed by (patient_name, insurance, policy_id)
        cons_lookup = {}
        for idx, crow in consolidated_df.iterrows():
            pn = _dental_bv_step3_norm_patient_key(crow.get(cons_patient_col, ""))
            ins = str(crow.get(cons_insurance_col, "")).strip().lower()
            pid = str(crow.get(cons_policyid_col, "")).strip().lower()
            date_val = crow.get(cons_date_col)
            key = (pn, ins, pid)
            try:
                dt = pd.to_datetime(date_val)
                if key not in cons_lookup or dt > cons_lookup[key][0]:
                    cons_lookup[key] = (dt, crow)
            except Exception:
                pass

        # Build column mapping for Consolidated file → output columns
        output_cols_lower = {c.strip().lower(): c for c in DENTAL_BV_OUTPUT_COLUMNS}
        step3_input_map = {
            k.strip().lower(): v for k, v in DENTAL_BV_STEP3_COLUMN_MAPPING.items()
        }

        cons_col_map = {}
        for src_col in consolidated_df.columns:
            sl = src_col.strip().lower()
            if sl in output_cols_lower:
                cons_col_map[src_col] = output_cols_lower[sl]
            elif _dental_bv_norm_col_key(src_col) in DENTAL_BV_OUTPUT_COL_ALIASES:
                cons_col_map[src_col] = DENTAL_BV_OUTPUT_COL_ALIASES[
                    _dental_bv_norm_col_key(src_col)
                ]
            elif sl in step3_input_map:
                cons_col_map[src_col] = step3_input_map[sl]

        # Match Raw Smilelink rows against Consolidated
        mapped_rows = []
        total_raw = len(raw_df)
        match_count = 0
        old_enough_count = 0

        for _, row in raw_df.iterrows():
            display_patient = _dental_bv_step3_patient_name_last_comma_first(
                row, lastname_col, firstname_col
            )
            pn = _dental_bv_step3_norm_patient_key(display_patient)
            ins = (
                str(row.get(raw_insurance_col, "")).strip().lower()
                if raw_insurance_col is not None
                else ""
            )
            pid = (
                str(row.get(raw_policyid_col, "")).strip().lower()
                if raw_policyid_col is not None
                else ""
            )
            key = (pn, ins, pid)

            if key not in cons_lookup:
                continue
            match_count += 1

            cons_date, cons_row = cons_lookup[key]
            diff_days = (today_date - cons_date).days
            if diff_days <= 350:
                continue
            old_enough_count += 1

            mapped = {col: "" for col in DENTAL_BV_OUTPUT_COLUMNS}

            # Fill from Consolidated row
            for src_col, out_col in cons_col_map.items():
                val = cons_row.get(src_col, "")
                if pd.isna(val):
                    val = ""
                mapped[out_col] = str(val).strip()

            # Patient Name, Insurance, Policy ID from Raw Smilelink (the matching keys)
            mapped["Patient Name"] = display_patient.strip()
            if raw_insurance_col is not None:
                raw_ins_val = row.get(raw_insurance_col, "")
                if pd.isna(raw_ins_val):
                    raw_ins_val = ""
                mapped["Insurance"] = str(raw_ins_val).strip()
            else:
                mapped["Insurance"] = ""
            if raw_policyid_col is not None:
                raw_pid_val = row.get(raw_policyid_col, "")
                if pd.isna(raw_pid_val):
                    raw_pid_val = ""
                mapped["Policy ID"] = str(raw_pid_val).strip()
            else:
                mapped["Policy ID"] = ""

            mapped["DOB"] = _dental_bv_format_date_mmddyyyy(mapped.get("DOB"))
            mapped["Appointment"] = _dental_bv_format_date_mmddyyyy(
                mapped.get("Appointment")
            )
            mapped["Subscriber DOB"] = _dental_bv_format_date_mmddyyyy(
                mapped.get("Subscriber DOB")
            )
            mapped["Received date"] = _dental_bv_format_date_mmddyyyy(
                mapped.get("Received date")
            )
            mapped["Work Date"] = _dental_bv_format_date_mmddyyyy(
                mapped.get("Work Date")
            )
            mapped["Date work"] = _dental_bv_format_date_mmddyyyy(
                mapped.get("Date work")
            )
            mapped_rows.append(mapped)

        if not mapped_rows:
            dental_bv_result_step3 = (
                f"⚠️ No rows qualified. Raw Smilelink: {total_raw} rows, "
                f"{match_count} matched Consolidated, "
                f"{old_enough_count} had Date > 350 days old."
            )
            dental_bv_step3_data = None
            dental_bv_step3_output = None
            _dental_bv_build_final_output()
            return redirect("/comparison?tab=dentalbv")

        result_df = pd.DataFrame(mapped_rows, columns=DENTAL_BV_OUTPUT_COLUMNS)
        result_df = result_df.fillna("")
        result_df["Insurance"] = result_df["Insurance"].apply(format_insurance_name)

        pre_filter_s3 = len(result_df)
        if "Remark" in result_df.columns:
            result_df = result_df[
                result_df["Remark"].fillna("").astype(str).str.strip().str.lower() != "updated"
            ].copy()
        updated_excluded_s3 = pre_filter_s3 - len(result_df)

        result_df = _dental_bv_set_smilelink_when_office_sl(result_df)
        dental_bv_step3_data = result_df

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            result_df.to_excel(writer, index=False, sheet_name="Step3")
            _apply_imagen_excel_sheet_styling(writer, "Step3", result_df)
        buf.seek(0)
        dental_bv_step3_output = buf.getvalue()

        _dental_bv_build_final_output()

        msg = (
            f"✅ Step 3: Raw Smilelink had <strong>{total_raw}</strong> rows, "
            f"<strong>{match_count}</strong> matched Consolidated, "
            f"<strong>{old_enough_count}</strong> had Date > 350 days."
        )
        if updated_excluded_s3 > 0:
            msg += f"<br>🚫 Excluded <strong>{updated_excluded_s3}</strong> row(s) with 'updated' remark."
        msg += f"<br>Final Step 3 output: <strong>{len(result_df)}</strong> rows."
        if files_rejected:
            msg += "<br>⚠️ Rejected: " + ", ".join(files_rejected)
        dental_bv_result_step3 = msg
        return redirect("/comparison?tab=dentalbv")
    except Exception as e:
        dental_bv_result_step3 = f"❌ Error processing Step 3: {str(e)}"
        dental_bv_step3_data = None
        dental_bv_step3_output = None
        return redirect("/comparison?tab=dentalbv")


@app.route("/download_dental_bv_step", methods=["POST"])
def download_dental_bv_step():
    """Download a specific step's output."""
    step = request.form.get("step", "")
    outputs = {
        "1": dental_bv_step1_output,
        "2": dental_bv_step2_output,
        "3": dental_bv_step3_output,
    }
    output = outputs.get(step)
    if output is None:
        return jsonify({"error": "No output for this step. Run the step first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Dental BV Step-{step} {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    return send_file(
        io.BytesIO(output),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/download_dental_bv_final", methods=["POST"])
def download_dental_bv_final():
    """Download the final combined Dental BV report."""
    if dental_bv_final_output is None:
        return jsonify({"error": "No final report to download. Complete steps and generate output first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Dental BV Report {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    return send_file(
        io.BytesIO(dental_bv_final_output),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/reset_dental_bv", methods=["POST"])
def reset_dental_bv():
    """Clear all Dental BV data and start fresh."""
    global dental_bv_step1_data, dental_bv_step2_data, dental_bv_step3_data
    global dental_bv_step1_output, dental_bv_step2_output, dental_bv_step3_output
    global dental_bv_result_step1, dental_bv_result_step2, dental_bv_result_step3
    global dental_bv_final_output

    try:
        dental_bv_step1_data = None
        dental_bv_step2_data = None
        dental_bv_step3_data = None
        dental_bv_step1_output = None
        dental_bv_step2_output = None
        dental_bv_step3_output = None
        dental_bv_result_step1 = None
        dental_bv_result_step2 = None
        dental_bv_result_step3 = None
        dental_bv_final_output = None
        return redirect("/comparison?tab=dentalbv")
    except Exception as e:
        dental_bv_result_step1 = f"❌ Error resetting: {str(e)}"
        return redirect("/comparison?tab=dentalbv")


# =============================
# Agent Productivity Tracker
# =============================


@app.route("/upload_apt", methods=["POST"])
def upload_apt():
    """Upload file for Agent Productivity Tracker."""
    global apt_data, apt_filename, apt_selected_sheet, apt_sheet_columns
    global apt_agent_col, apt_date_col
    global apt_remark_values, apt_result, apt_output

    try:
        if "file" not in request.files:
            apt_result = "❌ No file selected."
            return redirect("/comparison?tab=agentproductivity")

        f = request.files["file"]
        if not f or f.filename == "":
            apt_result = "❌ Empty file."
            return redirect("/comparison?tab=agentproductivity")

        original_name = f.filename
        f.seek(0)
        engine = "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
        all_sheets = pd.read_excel(f, sheet_name=None, engine=engine)

        cleaned = {}
        for sn, df in all_sheets.items():
            df.columns = df.columns.astype(str)
            df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
            cleaned[sn] = df

        apt_data = cleaned
        apt_filename = original_name
        apt_selected_sheet = None
        apt_sheet_columns = []
        apt_agent_col = None
        apt_date_col = None
        apt_remark_values = []
        apt_result = None
        apt_output = None
        return redirect("/comparison?tab=agentproductivity")
    except Exception as e:
        apt_result = f"❌ Error uploading file: {str(e)}"
        return redirect("/comparison?tab=agentproductivity")


@app.route("/apt_select_sheet", methods=["POST"])
def apt_select_sheet():
    """Select a sheet, populate columns, accept column selections, extract unique Remark values."""
    global apt_selected_sheet, apt_sheet_columns, apt_agent_col, apt_date_col
    global apt_remark_values, apt_result, apt_output

    try:
        sheet_name = request.form.get("sheet", "")
        if not sheet_name or not apt_data or sheet_name not in apt_data:
            apt_result = "❌ Invalid sheet selection."
            return redirect("/comparison?tab=agentproductivity")

        df = apt_data[sheet_name]
        apt_selected_sheet = sheet_name
        apt_sheet_columns = [c for c in df.columns if not str(c).startswith("Unnamed:")]

        agent_col = request.form.get("agent_col", "")
        date_col = request.form.get("date_col", "")

        if not agent_col or not date_col:
            apt_agent_col = None
            apt_date_col = None
            apt_remark_values = []
            apt_result = None
            apt_output = None
            return redirect("/comparison?tab=agentproductivity")

        apt_agent_col = agent_col
        apt_date_col = date_col

        remark_col = None
        for c in df.columns:
            if c.strip().lower() == "remark":
                remark_col = c
                break

        if remark_col is None:
            apt_result = f"❌ Sheet '{sheet_name}' does not have a 'Remark' column. Available columns: {', '.join(df.columns.tolist()[:20])}"
            apt_remark_values = []
            return redirect("/comparison?tab=agentproductivity")

        unique_remarks = df[remark_col].dropna().astype(str).str.strip().unique().tolist()
        unique_remarks = sorted([r for r in unique_remarks if r and r.lower() != "nan"])
        apt_remark_values = unique_remarks
        apt_result = None
        apt_output = None
        return redirect("/comparison?tab=agentproductivity")
    except Exception as e:
        apt_result = f"❌ Error loading sheet: {str(e)}"
        return redirect("/comparison?tab=agentproductivity")


def _apt_build_productivity(df, agent_col_name, date_col_name, remark_col, selected_lower):
    """Compute summary & detail productivity for a given agent/date column pair."""
    mask = df[remark_col].fillna("").astype(str).str.strip().str.lower().isin(selected_lower)
    filtered = df[mask].copy()
    if filtered.empty:
        return None, None, 0, 0

    # Case-insensitive agent identity: same spelling different casing → one agent for counts/averages.
    filtered["_agent_raw"] = filtered[agent_col_name].fillna("").astype(str).str.strip()
    filtered["_agent_key"] = filtered["_agent_raw"].str.lower()
    filtered["_workdate"] = pd.to_datetime(filtered[date_col_name], errors="coerce")
    filtered = filtered[(filtered["_agent_raw"] != "") & (filtered["_workdate"].notna())]
    if filtered.empty:
        return None, None, 0, 0

    def _apt_pick_agent_display(series):
        s = series.dropna().astype(str).str.strip()
        s = s[s != ""]
        if s.empty:
            return ""
        m = s.mode()
        if len(m) > 0:
            return m.iloc[0]
        return s.iloc[0]

    key_display = (
        filtered.groupby("_agent_key", sort=False)["_agent_raw"]
        .agg(_apt_pick_agent_display)
        .reset_index()
    )
    key_display.columns = ["_agent_key", "_agent_display"]

    detail_grouped = (
        filtered.groupby(["_agent_key", "_workdate"], sort=False)
        .size()
        .reset_index(name="Count")
    )
    detail_grouped = detail_grouped.merge(key_display, on="_agent_key", how="left")
    detail_grouped["Agent Name"] = detail_grouped["_agent_display"].fillna("")
    detail_grouped["Work Date"] = detail_grouped["_workdate"]
    detail_grouped = detail_grouped[["Agent Name", "Work Date", "Count"]]
    detail_grouped = detail_grouped.sort_values(["Agent Name", "Work Date"])

    summary_rows = []
    agents_data = {}
    for agent, grp in detail_grouped.groupby("Agent Name"):
        total_working_days = len(grp)
        total_count = int(grp["Count"].sum())
        productivity = round(total_count / total_working_days, 2) if total_working_days > 0 else 0
        summary_rows.append({
            "Agent Name": agent,
            "Total Working Days": total_working_days,
            "Total Count": total_count,
            "Avg Per Day": productivity,
        })
        agents_data[agent] = {
            "total_days": total_working_days,
            "total_count": total_count,
            "productivity": productivity,
            "dates": grp[["Work Date", "Count"]].values.tolist(),
        }

    summary_df = pd.DataFrame(summary_rows).sort_values("Agent Name")

    detail_rows = []
    for agent in sorted(agents_data.keys()):
        info = agents_data[agent]
        detail_rows.append({
            "Agent Name": agent,
            "Work Date": f"{info['total_days']} days",
            "Count": info["total_count"],
            "Avg Per Day": info["productivity"],
        })
        for work_date, count in info["dates"]:
            detail_rows.append({
                "Agent Name": "",
                "Work Date": work_date.strftime("%m/%d/%Y") if hasattr(work_date, "strftime") else str(work_date),
                "Count": int(count),
                "Avg Per Day": "",
            })
        detail_rows.append({"Agent Name": "", "Work Date": "", "Count": "", "Avg Per Day": ""})

    detail_df = pd.DataFrame(detail_rows, columns=["Agent Name", "Work Date", "Count", "Avg Per Day"])
    return summary_df, detail_df, len(filtered), len(summary_rows)


@app.route("/process_apt", methods=["POST"])
def process_apt():
    """Process agent productivity based on selected remarks."""
    global apt_result, apt_output, apt_selected_remarks

    try:
        selected_remarks = request.form.getlist("remarks")
        if not selected_remarks:
            apt_result = "❌ No remark values selected."
            return redirect("/comparison?tab=agentproductivity")

        if not apt_data or not apt_selected_sheet or apt_selected_sheet not in apt_data:
            apt_result = "❌ No sheet selected. Please upload a file and select a sheet first."
            return redirect("/comparison?tab=agentproductivity")

        if not apt_agent_col or not apt_date_col:
            apt_result = "❌ Agent/Auditor column or Date column not selected."
            return redirect("/comparison?tab=agentproductivity")

        df = apt_data[apt_selected_sheet]
        apt_selected_remarks = selected_remarks

        remark_col = None
        for c in df.columns:
            if c.strip().lower() == "remark":
                remark_col = c
                break
        if remark_col is None:
            apt_result = "❌ 'Remark' column not found in the sheet."
            return redirect("/comparison?tab=agentproductivity")

        if apt_agent_col not in df.columns:
            apt_result = f"❌ Selected Agent/Auditor column '{apt_agent_col}' not found."
            return redirect("/comparison?tab=agentproductivity")
        if apt_date_col not in df.columns:
            apt_result = f"❌ Selected Date column '{apt_date_col}' not found."
            return redirect("/comparison?tab=agentproductivity")

        selected_lower = {r.strip().lower() for r in selected_remarks}

        agent_summary, agent_detail, agent_rows, agent_count = _apt_build_productivity(
            df, apt_agent_col, apt_date_col, remark_col, selected_lower
        )

        if agent_summary is None:
            apt_result = "⚠️ No valid rows after filtering (empty names or invalid dates)."
            apt_output = None
            return redirect("/comparison?tab=agentproductivity")

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            agent_summary.to_excel(writer, index=False, sheet_name="Summary")
            _apply_imagen_excel_sheet_styling(writer, "Summary", agent_summary)
            agent_detail.to_excel(writer, index=False, sheet_name="Detail")
            _apply_imagen_excel_sheet_styling(writer, "Detail", agent_detail)
        buf.seek(0)
        apt_output = buf.getvalue()

        apt_result = (
            f"✅ Processed <strong>{agent_rows}</strong> rows for "
            f"<strong>{agent_count}</strong> agent(s) across "
            f"<strong>{len(selected_remarks)}</strong> remark value(s)."
        )
        return redirect("/comparison?tab=agentproductivity")
    except Exception as e:
        apt_result = f"❌ Error processing: {str(e)}"
        apt_output = None
        return redirect("/comparison?tab=agentproductivity")


@app.route("/download_apt", methods=["POST"])
def download_apt():
    """Download the agent productivity report."""
    if apt_output is None:
        return jsonify({"error": "No report to download. Run Calculate Productivity first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"Agent Productivity Report {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    return send_file(
        io.BytesIO(apt_output),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/reset_apt", methods=["POST"])
def reset_apt():
    """Clear all Agent Productivity Tracker data."""
    global apt_data, apt_filename, apt_selected_sheet, apt_sheet_columns
    global apt_agent_col, apt_date_col
    global apt_remark_values, apt_result, apt_output, apt_selected_remarks

    try:
        apt_data = None
        apt_filename = None
        apt_selected_sheet = None
        apt_sheet_columns = []
        apt_agent_col = None
        apt_date_col = None
        apt_remark_values = []
        apt_selected_remarks = []
        apt_result = None
        apt_output = None
        return redirect("/comparison?tab=agentproductivity")
    except Exception as e:
        apt_result = f"❌ Error resetting: {str(e)}"
        return redirect("/comparison?tab=agentproductivity")


# =============================
# NH Allocation Report
# =============================


@app.route("/upload_nh", methods=["POST"])
def upload_nh():
    """Upload first file for NH Allocation Report."""
    global nh_data, nh_filename, nh_selected_sheet, nh_remark_values
    global nh_selected_remarks, nh_filtered_df, nh_step2_files, nh_file2_data, nh_file2_filename
    global nh_result, nh_output

    try:
        if "file" not in request.files:
            nh_result = "❌ No file selected."
            return redirect("/comparison?tab=nhallocation")

        f = request.files["file"]
        if not f or f.filename == "":
            nh_result = "❌ Empty file."
            return redirect("/comparison?tab=nhallocation")

        original_name = f.filename
        f.seek(0)
        engine = "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
        all_sheets = pd.read_excel(f, sheet_name=None, engine=engine)

        cleaned = {}
        for sn, df in all_sheets.items():
            df.columns = df.columns.astype(str)
            df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
            cleaned[sn] = df

        nh_data = cleaned
        nh_filename = original_name
        nh_selected_sheet = None
        nh_remark_values = []
        nh_selected_remarks = []
        nh_filtered_df = None
        nh_step2_files = None
        nh_file2_data = None
        nh_file2_filename = None
        nh_result = f"✅ File uploaded: {original_name} ({len(cleaned)} sheet(s))"
        nh_output = None
        return redirect("/comparison?tab=nhallocation")
    except Exception as e:
        nh_result = f"❌ Error uploading file: {str(e)}"
        return redirect("/comparison?tab=nhallocation")


@app.route("/nh_select_sheet", methods=["POST"])
def nh_select_sheet():
    """Select a sheet and extract unique Remark values."""
    global nh_selected_sheet, nh_remark_values, nh_result, nh_filtered_df, nh_output

    try:
        sheet_name = request.form.get("sheet", "")
        if not sheet_name or not nh_data or sheet_name not in nh_data:
            nh_result = "❌ Invalid sheet selection."
            return redirect("/comparison?tab=nhallocation")

        df = nh_data[sheet_name]
        nh_selected_sheet = sheet_name
        nh_filtered_df = None
        nh_output = None

        remark_col = None
        for c in df.columns:
            if c.strip().lower() == "remark":
                remark_col = c
                break

        if remark_col is None:
            nh_result = f"❌ Sheet '{sheet_name}' does not have a 'Remark' column. Available columns: {', '.join(df.columns.tolist()[:20])}"
            nh_remark_values = []
            return redirect("/comparison?tab=nhallocation")

        unique_remarks = df[remark_col].dropna().astype(str).str.strip().unique().tolist()
        unique_remarks = sorted([r for r in unique_remarks if r and r.lower() != "nan"])
        nh_remark_values = unique_remarks
        nh_result = f"✅ Sheet '{sheet_name}' loaded. {len(unique_remarks)} unique remark value(s) found. Select values to exclude."
        return redirect("/comparison?tab=nhallocation")
    except Exception as e:
        nh_result = f"❌ Error loading sheet: {str(e)}"
        return redirect("/comparison?tab=nhallocation")


@app.route("/nh_filter_remarks", methods=["POST"])
def nh_filter_remarks():
    """Filter first file by excluding rows matching selected remark values."""
    global nh_selected_remarks, nh_filtered_df, nh_result, nh_output

    try:
        selected_remarks = request.form.getlist("remarks")
        if not selected_remarks:
            nh_result = "❌ No remark values selected to exclude."
            return redirect("/comparison?tab=nhallocation")

        if not nh_data or not nh_selected_sheet or nh_selected_sheet not in nh_data:
            nh_result = "❌ No sheet selected."
            return redirect("/comparison?tab=nhallocation")

        df = nh_data[nh_selected_sheet].copy()
        nh_selected_remarks = selected_remarks

        remark_col = None
        for c in df.columns:
            if c.strip().lower() == "remark":
                remark_col = c
                break

        if remark_col is None:
            nh_result = "❌ 'Remark' column not found."
            return redirect("/comparison?tab=nhallocation")

        original_count = len(df)
        selected_lower = {r.strip().lower() for r in selected_remarks}
        exclude_mask = df[remark_col].fillna("").astype(str).str.strip().str.lower().isin(selected_lower)
        filtered = df[~exclude_mask].copy()
        excluded_count = int(exclude_mask.sum())

        mapped_df = pd.DataFrame(columns=NH_OUTPUT_COLUMNS)
        input_cols_lower = {c.strip().lower(): c for c in filtered.columns}
        step1_map_lower = {k.strip().lower(): v for k, v in NH_STEP1_COLUMN_MAPPING.items()}

        for out_col in NH_OUTPUT_COLUMNS:
            out_lower = out_col.strip().lower()
            matched_input = None
            for inp_lower, inp_orig in input_cols_lower.items():
                if inp_lower in step1_map_lower and step1_map_lower[inp_lower] == out_col:
                    matched_input = inp_orig
                    break
            if matched_input is None:
                if out_lower in input_cols_lower:
                    matched_input = input_cols_lower[out_lower]
            if matched_input is None:
                for alias in NH_COLUMN_ALIASES.get(out_col, []):
                    alias_lower = alias.strip().lower()
                    if alias_lower in input_cols_lower:
                        matched_input = input_cols_lower[alias_lower]
                        break
            if matched_input is not None:
                mapped_df[out_col] = filtered[matched_input].values
            else:
                mapped_df[out_col] = ""

        # Step 1: Appointment Date / Appointment / variants → single output column "Appointment"
        raw_appt = _nh_coalesce_into_appointment_column(filtered)
        mapped_df["Appointment"] = raw_appt.values

        mapped_df = mapped_df.fillna("")
        nh_filtered_df = mapped_df

        nh_result = (
            f"✅ Excluded <strong>{excluded_count}</strong> row(s) matching selected remarks. "
            f"<strong>{len(nh_filtered_df)}</strong> row(s) remaining out of {original_count}. "
            f"Now upload the second file."
        )
        nh_output = None
        return redirect("/comparison?tab=nhallocation")
    except Exception as e:
        nh_result = f"❌ Error filtering: {str(e)}"
        return redirect("/comparison?tab=nhallocation")


def _nh_get_column_series(df_src, col_name):
    """Return a single Series when Excel duplicate headers make df[col] a DataFrame."""
    x = df_src[col_name]
    if isinstance(x, pd.DataFrame):
        return x.iloc[:, 0]
    return x


def _nh_coalesce_into_appointment_column(df_src):
    """Merge source columns into one Series for final output column 'Appointment'.

    Priority (first non-empty wins): Appointment Date, typo Appoinment Date, Appointment, Appointmen.
    """
    input_cols_lower = {c.strip().lower(): c for c in df_src.columns}
    ordered_keys = (
        "appointment date",
        "appoinment date",
        "appointment",
        "appointmen",
    )
    parts = []
    seen = set()
    for key in ordered_keys:
        if key not in input_cols_lower:
            continue
        c = input_cols_lower[key]
        if c in seen:
            continue
        seen.add(c)
        parts.append(_nh_get_column_series(df_src, c))
    if not parts:
        return pd.Series([""] * len(df_src), index=df_src.index, dtype=object)
    out = pd.Series([""] * len(df_src), index=df_src.index, dtype=object)
    _excel_err = {
        "#n/a",
        "#ref!",
        "#value!",
        "#null!",
        "#num!",
        "#div/0!",
        "#name?",
    }
    for ser in parts:
        strv = ser.astype(str)
        stripped = strv.str.strip()
        upper = stripped.str.upper()
        nonempty = (
            ser.notna()
            & (stripped != "")
            & (stripped.str.lower() != "nan")
            & (~upper.isin(_excel_err))
        )
        empty_out = out.astype(str).str.strip() == ""
        take = nonempty & empty_out
        out.loc[take] = ser.loc[take].astype(object)
    return out


def _nh_format_date_cell_mmddyyyy_or_keep(v):
    """NH Allocation date columns: MM/DD/YYYY when parseable; else keep original string/value."""
    if v is None:
        return ""
    try:
        if pd.isna(v) and not isinstance(v, str):
            return ""
    except (ValueError, TypeError):
        pass
    if isinstance(v, float) and pd.isna(v):
        return ""
    if isinstance(v, (pd.Timestamp, datetime)):
        ts = pd.Timestamp(v)
        return "" if pd.isna(ts) else ts.strftime("%m/%d/%Y")
    if hasattr(v, "dtype") and str(getattr(v, "dtype", "")).startswith("datetime64"):
        try:
            ts = pd.Timestamp(v)
            return "" if pd.isna(ts) else ts.strftime("%m/%d/%Y")
        except (ValueError, TypeError, OSError):
            pass

    if isinstance(v, (int, float)):
        fv = float(v)
        if 200 <= fv <= 100000:
            try:
                d = datetime(1899, 12, 30) + timedelta(days=fv)
                if 1900 <= d.year <= 2100:
                    return d.strftime("%m/%d/%Y")
            except (ValueError, OverflowError, OSError):
                pass
        parsed = pd.to_datetime(v, errors="coerce")
        if pd.notna(parsed):
            return parsed.strftime("%m/%d/%Y")
        return str(int(fv)) if fv == int(fv) else str(fv)

    s = str(v).strip()
    if not s or s.lower() == "nan":
        return ""
    if re.fullmatch(r"-?\d+\.?\d*", s):
        try:
            fv = float(s)
            if 200 <= fv <= 100000:
                d = datetime(1899, 12, 30) + timedelta(days=fv)
                if 1900 <= d.year <= 2100:
                    return d.strftime("%m/%d/%Y")
        except (ValueError, OverflowError, OSError):
            pass
    parsed = pd.to_datetime(s, errors="coerce", dayfirst=False)
    if pd.notna(parsed):
        return parsed.strftime("%m/%d/%Y")
    return s


def _nh_series_format_date_mmddyyyy_or_keep(series):
    if series is None:
        return pd.Series(dtype=object)
    return pd.Series(series).apply(_nh_format_date_cell_mmddyyyy_or_keep)


def _nh_format_date_like_cell_with_na(v):
    """NH date-like formatting rule:
    - blank / '-' / NaT / no-info variations -> 'N/A'
    - parseable date -> MM/DD/YYYY
    - otherwise keep original value as-is
    """
    if v is None:
        return "N/A"
    try:
        if pd.isna(v) and not isinstance(v, str):
            return "N/A"
    except (ValueError, TypeError):
        pass

    s = str(v).strip()
    if not s:
        return "N/A"

    s_lower = s.lower()
    nat_norm = re.sub(r"[\s\-_./]+", "", s_lower)
    if s == "-" or s_lower in {"nat", "none", "null", "n/a", "na"} or nat_norm == "nat":
        return "N/A"

    no_info_norm = re.sub(r"[\s\-_]+", "", s_lower)
    if no_info_norm == "noinfo":
        return "N/A"

    return _nh_format_date_cell_mmddyyyy_or_keep(v)


def _nh_series_format_appointment(series):
    if series is None:
        return pd.Series(dtype=object)
    return pd.Series(series).apply(_nh_format_date_like_cell_with_na)


def _nh_series_format_date_like_with_na(series):
    if series is None:
        return pd.Series(dtype=object)
    return pd.Series(series).apply(_nh_format_date_like_cell_with_na)


def _nh_map_file2_to_output_columns(df2):
    """Map a Step 2 dataframe to NH_OUTPUT_COLUMNS; returns a DataFrame with same columns."""
    mapped = pd.DataFrame(columns=NH_OUTPUT_COLUMNS)
    input_cols_lower = {c.strip().lower(): c for c in df2.columns}
    for out_col in NH_OUTPUT_COLUMNS:
        if out_col == "Appointment":
            raw = _nh_coalesce_into_appointment_column(df2)
            mapped[out_col] = raw.values
            continue
        out_lower = out_col.strip().lower()
        matched_input = None
        if out_lower in input_cols_lower:
            matched_input = input_cols_lower[out_lower]
        else:
            for alias in NH_COLUMN_ALIASES.get(out_col, []):
                alias_lower = alias.strip().lower()
                if alias_lower in input_cols_lower:
                    matched_input = input_cols_lower[alias_lower]
                    break
        if matched_input is not None:
            mapped[out_col] = df2[matched_input].values
        else:
            mapped[out_col] = ""
    return mapped.fillna("")


@app.route("/nh_upload_file2", methods=["POST"])
def nh_upload_file2():
    """Upload one or more Step 2 files; read all sheets from each and store for sheet selection."""
    global nh_step2_files, nh_file2_data, nh_file2_filename, nh_result, nh_output

    try:
        files = request.files.getlist("file")
        if not files or all(not f or f.filename == "" for f in files):
            nh_result = "❌ No file(s) selected for Step 2."
            return redirect("/comparison?tab=nhallocation")

        if nh_filtered_df is None:
            nh_result = "❌ Please complete Step 1 first."
            return redirect("/comparison?tab=nhallocation")

        step2_list = []
        for f in files:
            if not f or f.filename == "":
                continue
            original_name = f.filename
            f.seek(0)
            engine = "xlrd" if original_name.lower().endswith(".xls") else "openpyxl"
            all_sheets = pd.read_excel(f, sheet_name=None, engine=engine)
            cleaned = {}
            for sn, df in all_sheets.items():
                df = df.copy()
                df.columns = df.columns.astype(str)
                df = df.loc[:, ~df.columns.str.startswith("Unnamed:")]
                cleaned[sn] = df
            sheet_names = list(cleaned.keys())
            default_sheet = "Today" if "Today" in cleaned else (sheet_names[0] if sheet_names else None)
            if not sheet_names:
                nh_result = f"❌ No sheets found in '{original_name}'."
                return redirect("/comparison?tab=nhallocation")
            step2_list.append({
                "filename": original_name,
                "sheet_names": sheet_names,
                "sheets": cleaned,
                "default_sheet": default_sheet,
            })

        if not step2_list:
            nh_result = "❌ No valid file(s) to process."
            return redirect("/comparison?tab=nhallocation")

        nh_step2_files = step2_list
        nh_file2_data = None
        nh_file2_filename = None
        nh_output = None
        nh_result = f"✅ Uploaded {len(step2_list)} file(s). Select which sheet to merge for each file below, then click Merge."
        return redirect("/comparison?tab=nhallocation")
    except Exception as e:
        nh_result = f"❌ Error uploading: {str(e)}"
        return redirect("/comparison?tab=nhallocation")


@app.route("/nh_merge_step2_sheets", methods=["POST"])
def nh_merge_step2_sheets():
    """Merge Step 1 filtered data with selected sheet from each Step 2 file."""
    global nh_step2_files, nh_file2_data, nh_file2_filename, nh_result, nh_output

    try:
        if not nh_step2_files or nh_filtered_df is None:
            nh_result = "❌ No Step 2 files or Step 1 data. Upload files in Step 2 first."
            return redirect("/comparison?tab=nhallocation")

        mapped_list = []
        file_names = []
        total_step2_rows = 0

        for i, item in enumerate(nh_step2_files):
            key = f"sheet_{i}"
            selected_sheet = request.form.get(key)
            if not selected_sheet or selected_sheet not in item["sheets"]:
                selected_sheet = item["default_sheet"]
            df2 = item["sheets"][selected_sheet]
            mapped_df2 = _nh_map_file2_to_output_columns(df2)
            mapped_list.append(mapped_df2)
            file_names.append(item["filename"])
            total_step2_rows += len(mapped_df2)

        combined_df2 = pd.concat(mapped_list, ignore_index=True)
        combined_df2 = combined_df2.fillna("")

        nh_file2_data = combined_df2
        nh_file2_filename = ", ".join(file_names) if len(file_names) <= 3 else f"{len(file_names)} files"

        merged_df = pd.concat([nh_filtered_df, combined_df2], ignore_index=True)
        merged_df = merged_df.fillna("")
        for _nh_col in NH_DATE_COLUMNS_MM_DD_YYYY:
            if _nh_col in merged_df.columns:
                if _nh_col in {"Appointment", "DOS/DOB", "Subscriber DOB", "DOB"}:
                    merged_df[_nh_col] = _nh_series_format_appointment(
                        merged_df[_nh_col]
                    )
                else:
                    merged_df[_nh_col] = _nh_series_format_date_mmddyyyy_or_keep(
                        merged_df[_nh_col]
                    )

        # Apply Remark rules from Insurance: "NO INFO" -> "No Info"; MCD list -> "Not to Work" (except Office Name "Dr. Startaloo")
        if "Insurance" in merged_df.columns and "Remark" in merged_df.columns:
            ins = merged_df["Insurance"].astype(str).str.strip()
            ins_lower = ins.str.lower()
            no_info_mask = ins.str.upper() == "NO INFO"
            merged_df.loc[no_info_mask, "Remark"] = "No Info"
            mcd_mask = ins_lower.isin(NH_INSURANCE_NOT_TO_WORK)
            office_name_lower = None
            if "Office Name" in merged_df.columns:
                office_name_lower = (
                    merged_df["Office Name"].astype(str).str.strip().str.lower()
                )
                mcd_mask = mcd_mask & (office_name_lower != "dr. startaloo") & (
                    ~office_name_lower.str.startswith("nadg")
                )
            merged_df.loc[mcd_mask, "Remark"] = "Not to Work"
            # NADG* offices + specific insurances -> Not to Work (even though NADG is excluded from MCD list rule above)
            if office_name_lower is not None:
                nadg_special_mask = office_name_lower.str.startswith(
                    "nadg"
                ) & ins_lower.isin(NH_NADG_SPECIAL_NOT_TO_WORK_INSURANCE)
                merged_df.loc[nadg_special_mask, "Remark"] = "Not to Work"
            # Blank Remark -> "Workable"
            remark_blank = merged_df["Remark"].astype(str).str.strip() == ""
            merged_df.loc[remark_blank, "Remark"] = "Workable"

        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            merged_df.to_excel(writer, index=False, sheet_name="NH Allocation")
            _apply_imagen_excel_sheet_styling(writer, "NH Allocation", merged_df)
        buf.seek(0)
        nh_output = buf.getvalue()

        nh_step2_files = None

        files_summary = ", ".join(f"'{n}'" for n in file_names) if len(file_names) <= 3 else f"{len(file_names)} files"
        nh_result = (
            f"✅ Merge complete!<br>"
            f"File 1 (filtered): <strong>{len(nh_filtered_df)}</strong> rows<br>"
            f"Step 2 ({files_summary}): <strong>{total_step2_rows}</strong> rows combined (from selected sheets)<br>"
            f"Merged output: <strong>{len(merged_df)}</strong> total rows, {len(NH_OUTPUT_COLUMNS)} columns."
        )
        return redirect("/comparison?tab=nhallocation")
    except Exception as e:
        nh_result = f"❌ Error merging: {str(e)}"
        return redirect("/comparison?tab=nhallocation")


@app.route("/download_nh", methods=["POST"])
def download_nh():
    """Download the NH Allocation Report."""
    if nh_output is None:
        return jsonify({"error": "No report to download. Complete the merge step first."}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"NH Allocation Report {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    return send_file(
        io.BytesIO(nh_output),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=filename,
    )


@app.route("/reset_nh", methods=["POST"])
def reset_nh():
    """Clear all NH Allocation Report data."""
    global nh_data, nh_filename, nh_selected_sheet, nh_remark_values
    global nh_selected_remarks, nh_filtered_df, nh_step2_files, nh_file2_data, nh_file2_filename
    global nh_result, nh_output

    try:
        nh_data = None
        nh_filename = None
        nh_selected_sheet = None
        nh_remark_values = []
        nh_selected_remarks = []
        nh_filtered_df = None
        nh_step2_files = None
        nh_file2_data = None
        nh_file2_filename = None
        nh_result = None
        nh_output = None
        return redirect("/comparison?tab=nhallocation")
    except Exception as e:
        nh_result = f"❌ Error resetting: {str(e)}"
        return redirect("/comparison?tab=nhallocation")


# =============================
# General Comparison
# =============================


def _general_comparison_apply_updates(primary_df, main_df, key_columns, update_columns):
    """
    Core General Comparison matching/update logic.
    Matches primary rows to main on key_columns; copies update_columns from main.
    When main has multiple rows per key, prefer Remark in UPDATED/QCP/ASST; else last wins.
    Returns (updated_primary_df, matched_rows, updated_cells, error_message_or_None).
    """
    primary_df = primary_df.copy(deep=True)
    main_df = main_df.copy(deep=True)

    primary_df.columns = [str(col).strip() for col in primary_df.columns]
    main_df.columns = [str(col).strip() for col in main_df.columns]

    def _dedup_columns(df):
        seen = {}
        new_cols = []
        for c in df.columns:
            if c in seen:
                seen[c] += 1
                new_cols.append(f"{c}__dup{seen[c]}")
            else:
                seen[c] = 0
                new_cols.append(c)
        df.columns = new_cols
        return df

    primary_df = _dedup_columns(primary_df)
    main_df = _dedup_columns(main_df)

    for col in key_columns:
        if col not in primary_df.columns:
            return None, 0, 0, f"Key column '{col}' not found in primary sheet."
        if col not in main_df.columns:
            return None, 0, 0, f"Key column '{col}' not found in main dataset sheet."
    for col in update_columns:
        if col not in main_df.columns:
            return None, 0, 0, f"Update column '{col}' not found in main dataset sheet."
        if col not in primary_df.columns:
            return (
                None,
                0,
                0,
                f"Header not found: '{col}'. "
                "Please verify that the Primary and Secondary files have matching column names. "
                "Missing in Primary sheet.",
            )

    def normalize_val(v, is_patient_id=False):
        if isinstance(v, pd.Series):
            v = v.iloc[0] if len(v) > 0 else ""
        try:
            if pd.isna(v):
                return ""
        except (ValueError, TypeError):
            pass
        if is_patient_id:
            normalized = normalize_patient_id(v)
            if normalized is None:
                return ""
            return str(normalized).strip()
        s = str(v).strip()
        s = " ".join(s.split())
        return s.lower()

    is_pid_col = {}
    for col in key_columns:
        col_lower = str(col).lower().strip()
        is_pid_col[col] = (
            ("patient" in col_lower and "id" in col_lower)
            or col_lower in ["pid", "pat id", "patientid"]
        )

    def build_key(df_input):
        return df_input[key_columns].apply(
            lambda row: "|".join(
                normalize_val(row[col], is_patient_id=is_pid_col.get(col, False))
                for col in key_columns
            ),
            axis=1,
        )

    try:
        primary_keys = build_key(primary_df)
        main_keys = build_key(main_df)
    except Exception as e:
        return None, 0, 0, f"Error building keys: {str(e)}"

    main_key_to_indices = {}
    for idx, key in main_keys.items():
        if not key:
            continue
        main_key_to_indices.setdefault(key, []).append(idx)

    remark_col_main = None
    if "Remark" in update_columns and "Remark" in main_df.columns:
        remark_col_main = "Remark"
    preferred_remarks = {"UPDATED", "QCP", "ASST"}

    def choose_main_idx(indices):
        if not indices:
            return None
        if remark_col_main is not None:
            for idx in indices:
                rv = (
                    str(main_df.at[idx, remark_col_main]).strip().upper()
                    if pd.notna(main_df.at[idx, remark_col_main])
                    else ""
                )
                if rv in preferred_remarks:
                    return idx
        return indices[-1]

    main_key_map = {
        k: choose_main_idx(idxs) for k, idxs in main_key_to_indices.items()
    }

    matched_rows = 0
    updated_cells = 0
    for idx, key in primary_keys.items():
        if not key or key not in main_key_map:
            continue
        matched_rows += 1
        main_idx = main_key_map[key]
        for col in update_columns:
            try:
                value = (
                    main_df.at[main_idx, col] if col in main_df.columns else None
                )
                if pd.isna(value):
                    value = ""
                primary_df.at[idx, col] = value
                updated_cells += 1
            except Exception:
                continue

    return primary_df, matched_rows, updated_cells, None


@app.route("/load_general_primary", methods=["POST"])
def load_general_primary():
    """Load the primary file, capture sheet/column metadata for UI selection."""
    global general_primary_data, general_primary_filename, general_comparison_updated_data, general_comparison_result, general_comparison_output

    try:
        if "primary_file" not in request.files:
            return jsonify({"ok": False, "error": "No primary file provided."}), 400

        primary_file = request.files["primary_file"]
        if not primary_file or primary_file.filename == "":
            return jsonify({"ok": False, "error": "Empty primary file."}), 400

        primary_filename = secure_filename(primary_file.filename)

        # Read Excel file directly from memory (same approach as other modules)
        primary_file.seek(0)  # Reset file pointer to beginning
        excel_data = pd.read_excel(primary_file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets (same as other modules)
        cleaned_data = {}
        columns_by_sheet = {}
        for sheet_name, df in excel_data.items():
            # Convert column names to strings first, then remove columns that start with "Unnamed:"
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
            columns_by_sheet[sheet_name] = [str(col) for col in df_cleaned.columns]

        general_primary_data = cleaned_data
        general_primary_filename = primary_filename
        general_comparison_updated_data = None
        general_comparison_result = None
        general_comparison_output = ""

        return jsonify(
            {
                "ok": True,
                "filename": general_primary_filename,
                "sheets": list(cleaned_data.keys()),
                "columns": columns_by_sheet,
            }
        )
    except Exception as e:
        error_msg = str(e)
        # Provide more helpful error messages for common file format issues
        if "No such file" in error_msg or "cannot open" in error_msg.lower():
            error_msg = f"File format error: {error_msg}. Please ensure the file is a valid Excel file (.xlsx or .xls)."
        elif "Unsupported format" in error_msg or "not supported" in error_msg.lower():
            error_msg = f"Unsupported file format: {error_msg}. Please save your file as .xlsx format."
        return jsonify({"ok": False, "error": error_msg}), 500


@app.route("/load_general_main", methods=["POST"])
def load_general_main():
    """Load the main dataset file, capture sheet/column metadata for UI selection."""
    global general_main_data, general_main_filename, general_comparison_updated_data, general_comparison_result, general_comparison_output

    try:
        if "main_file" not in request.files:
            return (
                jsonify({"ok": False, "error": "No main dataset file provided."}),
                400,
            )

        main_file = request.files["main_file"]
        if not main_file or main_file.filename == "":
            return jsonify({"ok": False, "error": "Empty main dataset file."}), 400

        main_filename = secure_filename(main_file.filename)

        # Read Excel file directly from memory (same approach as other modules)
        main_file.seek(0)  # Reset file pointer to beginning
        excel_data = pd.read_excel(main_file, sheet_name=None, engine="openpyxl")

        # Remove "Unnamed:" columns from all sheets (same as other modules)
        cleaned_data = {}
        columns_by_sheet = {}
        for sheet_name, df in excel_data.items():
            # Convert column names to strings first, then remove columns that start with "Unnamed:"
            df.columns = df.columns.astype(str)
            df_cleaned = df.loc[
                :, ~df.columns.str.contains("^Unnamed:", na=False, regex=True)
            ]
            cleaned_data[sheet_name] = df_cleaned
            columns_by_sheet[sheet_name] = [str(col) for col in df_cleaned.columns]

        general_main_data = cleaned_data
        general_main_filename = main_filename
        general_comparison_updated_data = None
        general_comparison_result = None
        general_comparison_output = ""

        return jsonify(
            {
                "ok": True,
                "filename": general_main_filename,
                "sheets": list(cleaned_data.keys()),
                "columns": columns_by_sheet,
            }
        )
    except Exception as e:
        error_msg = str(e)
        # Provide more helpful error messages for common file format issues
        if "No such file" in error_msg or "cannot open" in error_msg.lower():
            error_msg = f"File format error: {error_msg}. Please ensure the file is a valid Excel file (.xlsx or .xls)."
        elif "Unsupported format" in error_msg or "not supported" in error_msg.lower():
            error_msg = f"Unsupported file format: {error_msg}. Please save your file as .xlsx format."
        return jsonify({"ok": False, "error": error_msg}), 500


@app.route("/run_general_comparison", methods=["POST"])
def run_general_comparison():
    global general_primary_data, general_main_data, general_primary_filename, general_main_filename
    global general_comparison_result, general_comparison_output, general_comparison_updated_data

    try:
        output_lines = []
        general_comparison_output = ""
        general_comparison_updated_data = None

        if not general_primary_data or not general_main_data:
            general_comparison_result = (
                "❌ Please upload both Primary and Main Dataset files first."
            )
            return redirect("/comparison?tab=general")

        primary_sheet = request.form.get("primary_sheet")
        main_sheet = request.form.get("main_sheet")
        key_columns = request.form.getlist("gc_key_columns")
        update_columns = request.form.getlist("gc_update_columns")

        if not primary_sheet or primary_sheet not in general_primary_data:
            general_comparison_result = "❌ Primary sheet is missing or invalid."
            return redirect("/comparison?tab=general")
        if not main_sheet or main_sheet not in general_main_data:
            general_comparison_result = "❌ Main dataset sheet is missing or invalid."
            return redirect("/comparison?tab=general")
        if not key_columns:
            general_comparison_result = "❌ Please select at least one key column."
            return redirect("/comparison?tab=general")
        if not update_columns:
            general_comparison_result = (
                "❌ Please select at least one column to update."
            )
            return redirect("/comparison?tab=general")

        primary_df = general_primary_data[primary_sheet].copy()
        main_df = general_main_data[main_sheet].copy()

        # Check if dataframes are empty
        if primary_df.empty:
            general_comparison_result = (
                "❌ Primary sheet is empty. Please check your file."
            )
            return redirect("/comparison?tab=general")
        if main_df.empty:
            general_comparison_result = (
                "❌ Main dataset sheet is empty. Please check your file."
            )
            return redirect("/comparison?tab=general")

        # Normalize column names (convert to string, strip whitespace)
        primary_df.columns = [str(col).strip() for col in primary_df.columns]
        main_df.columns = [str(col).strip() for col in main_df.columns]

        # Deduplicate column names to avoid Series ambiguity with .at[] access
        def _dedup_columns(df):
            seen = {}
            new_cols = []
            for c in df.columns:
                if c in seen:
                    seen[c] += 1
                    new_cols.append(f"{c}__dup{seen[c]}")
                else:
                    seen[c] = 0
                    new_cols.append(c)
            df.columns = new_cols
            return df

        primary_df = _dedup_columns(primary_df)
        main_df = _dedup_columns(main_df)

        # Validate columns exist (with helpful error messages showing available columns)
        for col in key_columns:
            if col not in primary_df.columns:
                available_cols = ", ".join(list(primary_df.columns)[:10])
                if len(primary_df.columns) > 10:
                    available_cols += f", ... ({len(primary_df.columns)} total)"
                general_comparison_result = f"❌ Key column '{col}' not found in primary sheet. Available columns: {available_cols}"
                return redirect("/comparison?tab=general")
            if col not in main_df.columns:
                available_cols = ", ".join(list(main_df.columns)[:10])
                if len(main_df.columns) > 10:
                    available_cols += f", ... ({len(main_df.columns)} total)"
                general_comparison_result = f"❌ Key column '{col}' not found in main dataset sheet. Available columns: {available_cols}"
                return redirect("/comparison?tab=general")
        for col in update_columns:
            if col not in main_df.columns:
                available_cols = ", ".join(list(main_df.columns)[:10])
                if len(main_df.columns) > 10:
                    available_cols += f", ... ({len(main_df.columns)} total)"
                general_comparison_result = f"❌ Update column '{col}' not found in main dataset sheet. Available columns: {available_cols}"
                return redirect("/comparison?tab=general")
            if col not in primary_df.columns:
                available_cols = ", ".join(list(primary_df.columns)[:10])
                if len(primary_df.columns) > 10:
                    available_cols += f", ... ({len(primary_df.columns)} total)"
                general_comparison_result = (
                    f"❌ Error: Header not found: '{col}'. "
                    f"Please verify that the Primary and Secondary files have matching column names. "
                    f"Missing in Primary sheet. Available columns: {available_cols}"
                )
                return redirect("/comparison?tab=general")

        def normalize_val(v, is_patient_id=False):
            """Normalize a value for key matching. Use patient ID normalization for Patient ID columns."""
            if isinstance(v, pd.Series):
                v = v.iloc[0] if len(v) > 0 else ""
            try:
                if pd.isna(v):
                    return ""
            except (ValueError, TypeError):
                pass

            if is_patient_id:
                normalized = normalize_patient_id(v)
                if normalized is None:
                    return ""
                return str(normalized).strip()

            s = str(v).strip()
            s = " ".join(s.split())
            return s.lower()

        def build_key(df_input):
            is_pid_col = {}
            for col in key_columns:
                col_lower = str(col).lower().strip()
                is_pid_col[col] = (
                    "patient" in col_lower and "id" in col_lower
                ) or col_lower in ["pid", "pat id", "patientid"]

            return df_input[key_columns].apply(
                lambda row: "|".join(
                    normalize_val(row[col], is_patient_id=is_pid_col.get(col, False))
                    for col in key_columns
                ),
                axis=1,
            )

        try:
            primary_keys = build_key(primary_df)
            main_keys = build_key(main_df)
        except Exception as e:
            general_comparison_result = f"❌ Error building keys: {str(e)}"
            return redirect("/comparison?tab=general")

        # Debug: Show sample keys for investigation
        output_lines.append("\n" + "=" * 80)
        output_lines.append("DEBUG: KEY GENERATION")
        output_lines.append("=" * 80)
        output_lines.append(f"\nSample keys from PRIMARY file (first 5 rows):")
        for idx in list(primary_keys.index[:5]):
            key_val = primary_keys[idx]
            key_display = key_val if key_val else "(empty)"
            row_data = {col: primary_df.at[idx, col] for col in key_columns}
            output_lines.append(
                f"  Row {idx}: Key='{key_display}' | Raw values: {row_data}"
            )

        output_lines.append(f"\nSample keys from MAIN file (first 5 rows):")
        for idx in list(main_keys.index[:5]):
            key_val = main_keys[idx]
            key_display = key_val if key_val else "(empty)"
            row_data = {col: main_df.at[idx, col] for col in key_columns}
            output_lines.append(
                f"  Row {idx}: Key='{key_display}' | Raw values: {row_data}"
            )

        # Map from key to main_df row index. When main has multiple rows per key,
        # prefer the row with Remark in ["UPDATED","QCP","ASST"] (so we pick new remark
        # not old); otherwise use last occurrence so later rows in file (newer data) win.
        main_key_to_indices = {}
        for idx, key in main_keys.items():
            if not key:
                continue
            if key not in main_key_to_indices:
                main_key_to_indices[key] = []
            main_key_to_indices[key].append(idx)

        remark_col_main = None
        if "Remark" in update_columns and "Remark" in main_df.columns:
            remark_col_main = "Remark"
        PREFERRED_REMARKS = {"UPDATED", "QCP", "ASST"}

        def choose_main_idx(indices):
            if not indices:
                return None
            if remark_col_main is not None:
                for idx in indices:
                    rv = (
                        str(main_df.at[idx, remark_col_main]).strip().upper()
                        if pd.notna(main_df.at[idx, remark_col_main])
                        else ""
                    )
                    if rv in PREFERRED_REMARKS:
                        return idx
            return indices[-1]  # last occurrence wins

        main_key_map = {
            k: choose_main_idx(idxs) for k, idxs in main_key_to_indices.items()
        }

        output_lines.append(
            f"\nUnique keys in PRIMARY: {primary_keys.nunique()} (total rows: {len(primary_keys)})"
        )
        output_lines.append(
            f"Unique keys in MAIN: {main_keys.nunique()} (total rows: {len(main_keys)})"
        )
        output_lines.append(f"Unique keys in MAIN (non-empty): {len(main_key_map)}")

        matched_rows = 0
        updated_cells = 0
        unmatched_keys = []
        matched_examples = []

        output_lines.append("\n" + "=" * 80)
        output_lines.append("DEBUG: MATCHING PROCESS")
        output_lines.append("=" * 80)

        for idx, key in primary_keys.items():
            if key and key in main_key_map:  # Only process non-empty keys
                matched_rows += 1
                main_idx = main_key_map[key]

                # Store first few matches as examples
                if len(matched_examples) < 3:
                    matched_examples.append(
                        {
                            "primary_row": idx,
                            "main_row": main_idx,
                            "key": key,
                            "updates": {},
                        }
                    )

                for col in update_columns:
                    try:
                        old_value = (
                            primary_df.at[idx, col]
                            if col in primary_df.columns
                            else None
                        )
                        value = (
                            main_df.at[main_idx, col]
                            if col in main_df.columns
                            else None
                        )
                        # Handle NaN values
                        if pd.isna(value):
                            value = ""
                        if pd.isna(old_value):
                            old_value = ""

                        # Store update info for examples
                        if (
                            len(matched_examples) > 0
                            and matched_examples[-1]["primary_row"] == idx
                        ):
                            matched_examples[-1]["updates"][col] = {
                                "old": str(old_value)[:50],
                                "new": str(value)[:50],
                            }

                        primary_df.at[idx, col] = value
                        updated_cells += 1
                    except Exception as e:
                        # Log error but continue with other columns
                        output_lines.append(
                            f"Warning: Error updating column '{col}' at row {idx}: {str(e)}"
                        )
            elif key:  # Non-empty key but no match found
                if len(unmatched_keys) < 5:  # Store first 5 unmatched keys
                    unmatched_keys.append(
                        {
                            "row": idx,
                            "key": key,
                            "raw_values": {
                                col: primary_df.at[idx, col] for col in key_columns
                            },
                        }
                    )

        # Show matching examples
        if matched_examples:
            output_lines.append(
                f"\n✅ Example matches (showing first {len(matched_examples)}):"
            )
            for ex in matched_examples:
                output_lines.append(
                    f"  Primary Row {ex['primary_row']} <-> Main Row {ex['main_row']}"
                )
                output_lines.append(f"    Key: '{ex['key']}'")
                for col, vals in ex["updates"].items():
                    output_lines.append(
                        f"    {col}: '{vals['old']}' -> '{vals['new']}'"
                    )

        # Show unmatched examples
        if unmatched_keys:
            output_lines.append(
                f"\n⚠️ Example unmatched keys from PRIMARY (showing first {len(unmatched_keys)}):"
            )
            for ex in unmatched_keys:
                output_lines.append(
                    f"  Row {ex['row']}: Key='{ex['key']}' | Raw values: {ex['raw_values']}"
                )
            if len(unmatched_keys) == 5:
                output_lines.append(f"  ... (showing first 5, there may be more)")

        # Build output workbook: replace only the selected primary sheet (all primary rows kept; no duplicate-row removal)
        updated_workbook = {
            name: df.copy() for name, df in general_primary_data.items()
        }
        updated_workbook[primary_sheet] = primary_df
        general_comparison_updated_data = updated_workbook

        output_lines.insert(0, "=" * 80)
        output_lines.insert(1, "GENERAL COMPARISON RESULTS")
        output_lines.insert(2, "=" * 80)
        output_lines.insert(
            3,
            f"Primary file: {general_primary_filename or 'N/A'} | Sheet: {primary_sheet}",
        )
        output_lines.insert(
            4, f"Main dataset: {general_main_filename or 'N/A'} | Sheet: {main_sheet}"
        )
        output_lines.insert(5, f"Key columns: {', '.join(key_columns)}")
        output_lines.insert(6, f"Update columns: {', '.join(update_columns)}")
        output_lines.insert(7, f"Rows in primary sheet: {len(primary_df)}")
        output_lines.insert(8, f"Rows in main sheet: {len(main_df)}")
        output_lines.insert(9, "")

        # Summary at the end
        output_lines.append("\n" + "=" * 80)
        output_lines.append("SUMMARY")
        output_lines.append("=" * 80)
        output_lines.append(f"Unique keys in primary: {primary_keys.nunique()}")
        output_lines.append(f"Unique keys in main: {len(main_key_map)} (non-empty)")
        output_lines.append(
            f"Matched rows (primary): {matched_rows} out of {len(primary_df)}"
        )
        output_lines.append(
            f"Match rate: {(matched_rows/len(primary_df)*100):.1f}%"
            if len(primary_df) > 0
            else "N/A"
        )
        output_lines.append(f"Total cells updated: {updated_cells}")

        if matched_rows == 0:
            output_lines.append("\n⚠️ WARNING: No rows were matched!")
            output_lines.append("\nTroubleshooting steps:")
            output_lines.append(
                "1. Check the DEBUG sections above to see sample keys from both files"
            )
            output_lines.append(
                "2. Verify key column values match exactly (after normalization)"
            )
            output_lines.append("3. Check for:")
            output_lines.append("   - Extra whitespace or hidden characters")
            output_lines.append("   - Case differences (keys are case-insensitive)")
            output_lines.append("   - Data type differences (numbers vs text)")
            output_lines.append("   - Missing or empty values in key columns")
            output_lines.append("4. Compare the 'Raw values' shown in DEBUG sections")
        else:
            output_lines.append(
                "\n✅ General comparison complete. Download the updated primary file."
            )

        general_comparison_output = "\n".join(output_lines)
        general_comparison_result = "✅ General comparison completed successfully."

        return redirect("/comparison?tab=general")

    except Exception as e:
        general_comparison_result = f"❌ Error during general comparison: {str(e)}"
        general_comparison_output = general_comparison_result
        return redirect("/comparison?tab=general")


@app.route("/reset_general", methods=["POST"])
def reset_general():
    """Reset all General Comparison state and return to the tab."""
    global general_primary_data, general_main_data, general_primary_filename, general_main_filename
    global general_comparison_result, general_comparison_output, general_comparison_updated_data

    try:
        general_primary_data = None
        general_main_data = None
        general_primary_filename = None
        general_main_filename = None
        general_comparison_result = (
            "🔄 General Comparison reset. All uploaded files and results cleared."
        )
        general_comparison_output = ""
        general_comparison_updated_data = None

        return redirect("/comparison?tab=general")
    except Exception as e:
        general_comparison_result = f"❌ Error resetting General Comparison: {str(e)}"
        return redirect("/comparison?tab=general")


# General Comparison export: these primary columns are written as MM/DD/YYYY when parseable.
GENERAL_COMPARISON_DATE_COLUMNS_MM_DD_YYYY = (
    "Pats Birth Date",
    "Next Appt",
    "Status",
)


def _general_comparison_df_format_date_cols_mmddyyyy(df):
    """Return a copy of df with named date columns formatted as MM/DD/YYYY strings for Excel."""
    out = df.copy()
    targets_lower = {
        t.strip().lower(): t for t in GENERAL_COMPARISON_DATE_COLUMNS_MM_DD_YYYY
    }

    def _gc_format_one_date(date_val):
        if pd.isna(date_val) or date_val == "":
            return ""
        try:
            if isinstance(date_val, pd.Timestamp):
                date_obj = date_val
            elif isinstance(date_val, str):
                date_obj = pd.to_datetime(date_val, errors="coerce")
                if pd.isna(date_obj):
                    return str(date_val)
            else:
                date_obj = pd.to_datetime(date_val, errors="coerce")
                if pd.isna(date_obj):
                    return str(date_val)
            return date_obj.strftime("%m/%d/%Y")
        except (ValueError, TypeError, AttributeError):
            return str(date_val)

    for c in list(out.columns):
        if str(c).strip().lower() not in targets_lower:
            continue
        out[c] = out[c].apply(_gc_format_one_date)
        out[c] = out[c].astype(str)
    return out


@app.route("/download_general_comparison", methods=["POST"])
def download_general_comparison():
    data_to_write = general_comparison_updated_data or general_primary_data
    if not data_to_write:
        return jsonify({"error": "No general comparison data available"}), 400

    filename = request.form.get("filename", "").strip()
    if not filename:
        date_str = datetime.now().strftime("%m_%d_%Y")
        filename = f"General Comparison {date_str}.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    try:
        import tempfile

        temp_fd, temp_path = tempfile.mkstemp(suffix=".xlsx")

        try:
            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                for sheet_name, df in data_to_write.items():
                    df_export = _general_comparison_df_format_date_cols_mmddyyyy(df)
                    df_export.to_excel(
                        writer, sheet_name=sheet_name, index=False
                    )
                    _apply_imagen_excel_sheet_styling(
                        writer, sheet_name, df_export
                    )

            return send_file(temp_path, as_attachment=True, download_name=filename)

        finally:
            os.close(temp_fd)
            if os.path.exists(temp_path):
                os.unlink(temp_path)

    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == "__main__":
    import os

    port = int(os.environ.get("PORT", 5002))
    # Enable debug mode for auto-reload during development
    debug = (
        os.environ.get("FLASK_ENV") == "development"
        or os.environ.get("FLASK_DEBUG", "True").lower() == "true"
    )

    use_reloader = os.environ.get("FLASK_USE_RELOADER", "false").lower() == "true"
    print("🚀 Starting Excel Comparison Tool...")
    print(f"📱 Open your browser and go to: http://localhost:{port}")
    print(f"🔄 Debug: {debug}, Reloader: {use_reloader}")
    # Carrier mappings are read once at startup; restart when one is saved.
    mapping_files = [
        os.path.join(imagen_row_form.IMAGEN_MAPPINGS_DIR, name)
        for name in sorted(os.listdir(imagen_row_form.IMAGEN_MAPPINGS_DIR))
        if name.endswith(".json")
    ] if os.path.isdir(imagen_row_form.IMAGEN_MAPPINGS_DIR) else []
    app.run(
        debug=debug,
        host="0.0.0.0",
        port=port,
        use_reloader=use_reloader,
        extra_files=mapping_files,
    )
