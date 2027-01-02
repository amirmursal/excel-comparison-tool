"""Imagen allocation row form: URL params, PDF fill-in, and output PDF."""

import io
import itertools
import logging
import os
import re
import tempfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from typing import NamedTuple

from urllib.parse import unquote_plus

logger = logging.getLogger(__name__)


FORM_FIELDS = (
    ("patient_name", "Patient Name"),
    ("patient_dob", "Patient DOB"),
    ("subscriber_name", "Subscriber Name"),
    ("subscriber_dob", "Subscriber DOB"),
    ("pms_subscriber_id", "(PMS) Subscriber ID"),
    ("pms_payer", "(PMS) Payer"),
    ("appointment_date", "Appointment Date"),
    ("provider_name", "Provider Name"),
    ("location", "Location"),
    ("pms_patient_id", "(PMS) Patient ID"),
)

# Optional fields (form + PDF only; not allocation URL contract).
PERSONAL_DETAIL_FORM_FIELDS = (
    ("insurance_mailing_address", "Insurance Mailing Address"),
    ("insurance_company_phone", "Insurance Company/Phone #"),
    ("payer_id", "Payer ID #"),
    ("plan_id", "Plan ID"),
    ("group_name", "Group Name"),
    ("group_number", "Group Number"),
    ("provider_network_status", "Provider Network Status"),
)
BENEFIT_DETAIL_FORM_FIELDS = (
    ("effective_date_of_plan", "Effective Date of Plan"),
    ("calendar_or_fiscal_year", "Calendar or Fiscal Year"),
    ("annual_max_amount", "Annual Max Amount"),
    ("individual_deductible", "Individual Deductible"),
    ("family_deductible", "Family Deductible"),
    ("annual_max_remaining", "Annual Max Remaining"),
    ("individual_deductible_met", "Individual Deductible Remaining"),
    ("family_deductible_met", "Family Deductible Remaining"),
    (
        "preventative_subject_to_annual_max",
        "Does Max Apply to Preventative",
    ),
)
COVERAGE_DETAIL_FORM_FIELDS = (
    ("preventative", "Preventative"),
    ("basic", "Basic"),
    ("major", "Major"),
    ("endo", "Endo"),
    ("perio", "Perio"),
    ("oral_surgery", "Oral Surgery"),
    ("waiting_periods", "Waiting Periods? Y/N – Which procedures?"),
)
# Filled from the PDF. Shown on the form, but not required.
PDF_ONLY_FIELDS = (
    ("periodic_exams", "Periodic Exams (D0120)"),
    ("periodic_exams_limitations", "Periodic Exams (D0120) Limitations"),
    ("limited_exams", "Limited Exams (D0140):"),
    ("limited_exams_limitations", "Limited Exams (D0140) Limitations"),
    ("fmx_pano_frequency", "FMX/Pano Frequency (D0210/D0330)"),
    ("fmx_pano_frequency_limitations", "FMX/Pano Frequency (D0210/D0330) Limitations"),
    ("pas_d0220", "D0220: PAs"),
    ("pas_d0220_limitations", "D0220: PAs Limitations"),
    ("bitewings_d0274", "Bitewings (D0274)"),
    ("bitewings_d0274_limitations", "Bitewings (D0274) Limitations"),
    ("prophy_coverage", "Prophy (D1120 or D1110)"),
    ("fluoride_d1206", "Fluoride (D1206)"),
    ("fluoride_d1206_limitations", "Fluoride (D1206) Limitations"),
    ("sealants_d1351", "Sealants (D1351)"),
    ("sealants_limitations", "Sealants (D1351) Limitations"),
    ("prophy_limitations", "Prophy (D1120 or D1110) Limitations"),
    ("posterior_composite_d2391", "D2391 Posterior Composite"),
    ("posterior_composite_d2391_limitations", "D2391 Posterior Composite Limitations"),
    ("crown_d2740", "D2740 Posterior Crown:"),
    ("crown_d2740_limitations", "D2740 Posterior Crown Limitations"),
    ("buildup_d2950", "D2950 Build Up"),
    ("buildup_d2950_limitations", "D2950 Build Up Limitations"),
    ("endo_d3310", "Endo D3310"),
    ("endo_d3310_limitations", "Endo D3310 Limitations"),
    ("perio_maint", "Perio Maintenance (D4910)"),
    ("perio_maint_limitations", "Perio Maintenance (D4910) Limitations"),
    ("srp_d4341", "Scaling & Root Planning (D4341/D4342)"),
    ("srp_d4341_limitations", "Scaling & Root Planning (D4341/D4342) Limitations"),
    ("arestin_d4381", "D4381 Arestin"),
    ("arestin_d4381_limitations", "D4381 Arestin Limitations"),
    ("fmd_d4355", "D4355 FMD"),
    ("fmd_d4355_limitations", "D4355 FMD Limitations"),
    ("denture_d5110", "D5110 Denture"),
    ("denture_d5110_limitations", "D5110 Denture Limitations"),
    ("implant_d6010", "D6010 Implant"),
    ("implant_d6010_limitations", "D6010 Implant Limitations"),
    ("abutment_d6057", "D6057 Abutment"),
    ("abutment_d6057_limitations", "D6057 Abutment Limitations"),
    ("implant_crown_d6058", "D6058 Implant Crown"),
    ("implant_crown_d6058_limitations", "D6058 Implant Crown Limitations"),
    ("simple_extraction_d7140", "D7140 Simple Extraction"),
    ("simple_extraction_d7140_limitations", "D7140 Simple Extraction Limitations"),
    ("surgical_extraction_d7210", "D7210 Surgical Extraction"),
    ("surgical_extraction_d7210_limitations", "D7210 Surgical Extraction Limitations"),
    ("bone_graft_d7953", "D7953 Bone Graft"),
    ("bone_graft_d7953_limitations", "D7953 Bone Graft Limitations"),
    ("palliative_d9110", "D9110 Palliative"),
    ("palliative_d9110_limitations", "D9110 Palliative Limitations"),
    ("sedation_d9223", "D9223 Sedation"),
    ("sedation_d9223_limitations", "D9223 Sedation Limitations"),
    ("nitrous_d9230", "D9230 Nitrous"),
    ("nitrous_d9230_limitations", "D9230 Nitrous Limitations"),
    ("nightguard_d9944", "D9944 Occlusal Guard/Limitation"),
    ("nightguard_d9944_limitations", "D9944 Occlusal Guard Limitations"),
    ("orthodontics_coverage", "Orthodontics"),
    ("ortho_deductible", "Ortho Deductible"),
)
# Output-PDF rows that can take a typed note. A category is ignored unless it
# is in this map, so "Other - See plan notes" does not create an extra field.
_PLAN_NOTE_TARGETS = {
    "diagnostic: limited exam": (
        "limited_exams_limitations",
        "Limited Exams (D0140) Limitations",
    ),
    "diagnostic: xray - pa": (
        "pas_d0220_limitations",
        "D0220: PAs Limitations",
    ),
    "preventive: fluoride": (
        "fluoride_d1206_limitations",
        "Fluoride (D1206) Limitations",
    ),
    "preventive: sealant": (
        "sealants_limitations",
        "Sealants (D1351) Limitations",
    ),
    "restorative": (
        "posterior_composite_d2391_limitations",
        "D2391 Posterior Composite Limitations",
    ),
    "restorative: crowns": (
        "crown_d2740_limitations",
        "D2740 Posterior Crown Limitations",
    ),
    "restorative: buildups": (
        "buildup_d2950_limitations",
        "D2950 Build Up Limitations",
    ),
    "periodontics: debridement": (
        "fmd_d4355_limitations",
        "D4355 FMD Limitations",
    ),
    "periodontics: arestin": (
        "arestin_d4381_limitations",
        "D4381 Arestin Limitations",
    ),
    "periodontics: perio maintenance": (
        "perio_maint_limitations",
        "Perio Maintenance (D4910) Limitations",
    ),
    "endodontics": (
        "endo_d3310_limitations",
        "Endo D3310 Limitations",
    ),
    "orthodontics": ("orthodontics_notes", "Orthodontics Limitations"),
    "adjunct": (
        "palliative_d9110_limitations",
        "D9110 Palliative Limitations",
    ),
    "adjunct: sedation": (
        "sedation_d9223_limitations",
        "D9223 Sedation Limitations",
    ),
    "adjunct: conscious sedation": (
        "nitrous_d9230_limitations",
        "D9230 Nitrous Limitations",
    ),
    "adjunct: nightguards": (
        "nightguard_d9944_limitations",
        "D9944 Occlusal Guard Limitations",
    ),
    "d7953 bone graft": (
        "bone_graft_d7953_limitations",
        "D7953 Bone Graft Limitations",
    ),
    "d7953 bone graft percentage": (
        "bone_graft_d7953",
        "D7953 Bone Graft Percentage",
    ),
}
# These output rows never get a typed plan-note field.
_PLAN_NOTE_NO_TEXT_FIELD = {"orthodontics"}
EV_FREQUENCY_FORM_FIELDS = (
    ("age_limit_fluoride", "Age Limit on Fluoride?"),
    ("age_limit_sealants", "Age Limit on Sealants"),
)
BV_FREQUENCY_FORM_FIELDS = (
    ("perm_molars_only", "Perm Molars only?"),
    (
        "downgrades_posterior_composites",
        "Fillings Downgrade(D2391)",
    ),
    ("crowns_downgrade", "Crowns Downgrade:"),
    ("paid_at_prep_or_seat", "Paid at Prep or Seat Date?"),
    (
        "frequency_d4910_d1110",
        "Frequency of D4910 combined with D1110?",
    ),
    ("quads_allowed_one_day", "How many quads allowed in one day?"),
)
FREQUENCY_DETAIL_FORM_FIELDS = EV_FREQUENCY_FORM_FIELDS + BV_FREQUENCY_FORM_FIELDS
ORTHO_DETAIL_FORM_FIELDS = (
    ("ortho_age_limits", "Age Limits"),
    ("ortho_lifetime_max", "Ortho Lifetime Max"),
    ("ortho_ltm_remaining", "Ortho LTM Remaining"),
)
BV_HISTORY_FORM_FIELDS = (
    ("exam", "Exam"),
    ("prophy", "Prophy"),
    ("bitewings", "Bitewings"),
    ("fluoride", "Fluoride"),
    ("pano_fmx", "Pano/ FMX"),
)
EV_VERIFICATION_FORM_FIELDS = (
    ("verified_by", "Verified By"),
    ("date_verified", "Date Verified"),
)
DETAIL_FORM_FIELDS = BV_HISTORY_FORM_FIELDS + EV_VERIFICATION_FORM_FIELDS
BV_REQUIRED_FORM_FIELDS = (
    ("coordination_of_benefits", "Coordination of Benefits"),
    (
        "deductible_applies_to",
        "Deductible Applies to: Prev/Basic/Major/Ortho",
    ),
    ("missing_tooth_clause", "Missing Tooth Clause? Y/N"),
    ("fmx_pano_shared_freq", "FMX/Pano Shared freq? Yes/No"),
)
# History is bold only when someone types it. Verification stays typed.
HISTORY_MANUAL_FIELD_KEYS = tuple(key for key, _label in DETAIL_FORM_FIELDS)
HISTORY_PDF_FIELD_KEYS = tuple(key for key, _label in BV_HISTORY_FORM_FIELDS)

OPTIONAL_FIELD_SECTIONS = (
    ("Personal Information", PERSONAL_DETAIL_FORM_FIELDS),
    ("Benefit Breakdown", BENEFIT_DETAIL_FORM_FIELDS),
    ("Coverage", COVERAGE_DETAIL_FORM_FIELDS),
    ("", BV_REQUIRED_FORM_FIELDS),
    ("Frequencies", FREQUENCY_DETAIL_FORM_FIELDS),
    ("Orthodontics", ORTHO_DETAIL_FORM_FIELDS),
    ("History", DETAIL_FORM_FIELDS),
)

OPTIONAL_FORM_FIELDS = tuple(
    field
    for _title, fields in OPTIONAL_FIELD_SECTIONS
    for field in fields
)

FORM_FIELD_KEYS = tuple(key for key, _label in FORM_FIELDS)
OPTIONAL_FORM_FIELD_KEYS = tuple(key for key, _label in OPTIONAL_FORM_FIELDS)
PDF_ONLY_FIELD_KEYS = tuple(key for key, _label in PDF_ONLY_FIELDS)
# Visible inputs on the one-page EV PDF, through Age Limit on Sealants,
# plus Verified By and Date Verified.
EV_FORM_FIELD_KEYS = FORM_FIELD_KEYS + tuple(
    key
    for key, _label in (
        PERSONAL_DETAIL_FORM_FIELDS
        + BENEFIT_DETAIL_FORM_FIELDS
        + COVERAGE_DETAIL_FORM_FIELDS
    )
) + (
    "age_limit_fluoride",
    "age_limit_sealants",
    "ortho_age_limits",
    "ortho_lifetime_max",
    "ortho_ltm_remaining",
    "verified_by",
    "date_verified",
)
# DD INS has its own EV required list. It starts as the EV list without
# Plan ID; trim it here once the DD INS field mapping is final.
DD_INS_EV_FORM_FIELD_KEYS = tuple(
    key for key in EV_FORM_FIELD_KEYS if key != "plan_id"
)
# DD ToolKit has its own EV required list too, starting from the same
# EV-without-Plan-ID list. Trim it once the DD ToolKit mapping is final.
DD_TOOLKIT_EV_FORM_FIELD_KEYS = tuple(
    key for key in EV_FORM_FIELD_KEYS if key != "plan_id"
)
EV_PLAN_NOTE_FIELD_KEYS = (
    "limited_exams_limitations",
    "fluoride_d1206_limitations",
    "sealants_limitations",
)
ALL_FORM_FIELD_KEYS = FORM_FIELD_KEYS + OPTIONAL_FORM_FIELD_KEYS + PDF_ONLY_FIELD_KEYS
_FILL_FIELDS = FORM_FIELDS + OPTIONAL_FORM_FIELDS + PDF_ONLY_FIELDS


def _wide_row(label, *fields):
    """Row whose value spans Percentage + Limitations. A field is a key, or
    (key, small label) when the row holds more than one input."""
    return {
        "label": label,
        "fields": [(f, "") if isinstance(f, str) else f for f in fields],
    }


def _split_row(label, percentage, limitations=""):
    """Row with its own Percentage and Limitations cells."""
    return {"label": label, "percentage": percentage, "limitations": limitations}


_GAP_ROW = {"gap": True}

# The form page, row by row as in the BV output PDF (build_output_pdf_bytes).
# test_form_rows_match_the_bv_pdf fails when the two differ.
FORM_LAYOUT = (
    ("Personal Information", (
        _wide_row(
            "Location Name/ Doctor Name",
            ("location", "Location"), ("provider_name", "Provider Name"),
        ),
        _wide_row("Appointment Date", "appointment_date"),
        _wide_row("Patient name, DOB", ("patient_name", "Name"), ("patient_dob", "DOB")),
        _wide_row(
            "Subscriber Name, DOB", ("subscriber_name", "Name"), ("subscriber_dob", "DOB")
        ),
        _wide_row("Subscriber ID #", "pms_subscriber_id"),
        _wide_row("Patient ID #", "pms_patient_id"),
        _wide_row(
            "Insurance Company/Phone #",
            ("pms_payer", "(PMS) Payer"),
            ("insurance_company_phone", "Company/Phone # (printed on the PDF)"),
        ),
        _wide_row("Insurance Mailing Address", "insurance_mailing_address"),
        _wide_row("Payer ID #", "payer_id"),
        _wide_row("Plan ID", "plan_id"),
        _wide_row("Group Name", "group_name"),
        _wide_row("Group Number", "group_number"),
        _wide_row("Provider Network Status", "provider_network_status"),
        _wide_row("Coordination of Benefits", "coordination_of_benefits"),
    )),
    ("Benefit Breakdown", (
        _wide_row("Effective Date of Plan", "effective_date_of_plan"),
        _wide_row("Calendar or Fiscal Year", "calendar_or_fiscal_year"),
        _wide_row("Annual Max Amount", "annual_max_amount"),
        _wide_row("Annual Max Remaining", "annual_max_remaining"),
        _wide_row("Individual Deductible", "individual_deductible"),
        _wide_row("Individual Deductible Remaining", "individual_deductible_met"),
        _wide_row("Family Deductible", "family_deductible"),
        _wide_row("Family Deductible Remaining", "family_deductible_met"),
        _wide_row("Deductible Applies to: Prev/Basic/Major/Ortho", "deductible_applies_to"),
        _wide_row("Does Max Apply to Preventative", "preventative_subject_to_annual_max"),
    )),
    ("Coverage Percentage & Limitations", (
        _wide_row("Preventative", "preventative"),
        _wide_row("Basic", "basic"),
        _wide_row("Major", "major"),
        _wide_row("Endo", "endo"),
        _wide_row("Perio", "perio"),
        _wide_row("Oral Surgery", "oral_surgery"),
        _wide_row("Missing Tooth Clause? Y/N Notes", "missing_tooth_clause"),
        _wide_row("Waiting Periods? Y/N – Which procedures?", "waiting_periods"),
    )),
    ("Frequencies, Coverage & Limitations", (
        {"columns": ("Percentage", "Limitations")},
        _split_row("Periodic Exams (D0120)", "periodic_exams", "periodic_exams_limitations"),
        _split_row("Limited Exams (D0140):", "limited_exams", "limited_exams_limitations"),
        _split_row(
            "FMX/Pano Frequency (D0210/D0330)",
            "fmx_pano_frequency", "fmx_pano_frequency_limitations",
        ),
        _wide_row("FMX/Pano Shared freq? Yes/No", "fmx_pano_shared_freq"),
        _split_row("D0220: PAs", "pas_d0220", "pas_d0220_limitations"),
        _split_row("Bitewings (D0274)", "bitewings_d0274", "bitewings_d0274_limitations"),
        _split_row("Prophy (D1120 or D1110)", "prophy_coverage", "prophy_limitations"),
        _split_row("Fluoride (D1206)", "fluoride_d1206", "fluoride_d1206_limitations"),
        _wide_row("Age Limit on Fluoride?", "age_limit_fluoride"),
        _split_row("Sealants (D1351)", "sealants_d1351", "sealants_limitations"),
        _wide_row("Age Limit on Sealants", "age_limit_sealants"),
        _wide_row("Perm Molars only?", "perm_molars_only"),
        _GAP_ROW,
        _split_row(
            "D2391 Posterior Composite",
            "posterior_composite_d2391", "posterior_composite_d2391_limitations",
        ),
        _wide_row("Fillings Downgrade(D2391)", "downgrades_posterior_composites"),
        _GAP_ROW,
        _split_row("D2740 Posterior Crown:", "crown_d2740", "crown_d2740_limitations"),
        _wide_row("Crowns Downgrade:", "crowns_downgrade"),
        _split_row("D2950 Build Up", "buildup_d2950", "buildup_d2950_limitations"),
        _wide_row("Paid at Prep or Seat Date?", "paid_at_prep_or_seat"),
        _split_row("Endo D3310", "endo_d3310", "endo_d3310_limitations"),
        _GAP_ROW,
        _split_row("Perio Maintenance (D4910)", "perio_maint", "perio_maint_limitations"),
        _wide_row("Frequency of D4910 combined with D1110?", "frequency_d4910_d1110"),
        _split_row(
            "Scaling & Root Planning (D4341/D4342)", "srp_d4341", "srp_d4341_limitations"
        ),
        _wide_row("How many quads allowed in one day?", "quads_allowed_one_day"),
        _split_row("D4381 Arestin", "arestin_d4381", "arestin_d4381_limitations"),
        _split_row("D4355 FMD", "fmd_d4355", "fmd_d4355_limitations"),
        _GAP_ROW,
        _split_row("D5110 Denture", "denture_d5110", "denture_d5110_limitations"),
        _GAP_ROW,
        _split_row("D6010 Implant", "implant_d6010", "implant_d6010_limitations"),
        _split_row("D6057 Abutment", "abutment_d6057", "abutment_d6057_limitations"),
        _split_row(
            "D6058 Implant Crown", "implant_crown_d6058", "implant_crown_d6058_limitations"
        ),
        _split_row(
            "D7140 Simple Extraction",
            "simple_extraction_d7140", "simple_extraction_d7140_limitations",
        ),
        _split_row(
            "D7210 Surgical Extraction",
            "surgical_extraction_d7210", "surgical_extraction_d7210_limitations",
        ),
        _split_row("D7953 Bone Graft", "bone_graft_d7953", "bone_graft_d7953_limitations"),
        _split_row("D9110 Palliative", "palliative_d9110", "palliative_d9110_limitations"),
        _split_row("D9223 Sedation", "sedation_d9223", "sedation_d9223_limitations"),
        _split_row("D9230 Nitrous", "nitrous_d9230", "nitrous_d9230_limitations"),
        _split_row(
            "D9944 Occlusal Guard/Limitation", "nightguard_d9944", "nightguard_d9944_limitations"
        ),
    )),
    ("Orthodontics", (
        _split_row("Orthodontics", "orthodontics_coverage"),
        _wide_row("Age Limits", "ortho_age_limits"),
        _wide_row("Ortho Lifetime Max", "ortho_lifetime_max"),
        _wide_row("Ortho LTM Remaining", "ortho_ltm_remaining"),
        _wide_row("Ortho Deductible", "ortho_deductible"),
    )),
    ("History", (
        _wide_row("Exam", "exam"),
        _wide_row("Prophy", "prophy"),
        _wide_row("Bitewings", "bitewings"),
        _wide_row("Fluoride", "fluoride"),
        _wide_row("Pano/ FMX", "pano_fmx"),
    )),
    ("", (
        _wide_row("Verified By", "verified_by"),
        _wide_row("Date Verified", "date_verified"),
    )),
)

_FIELD_PATTERNS = {
    "patient_name": [
        r"patient\s*name\s*[:\-]\s*(.+)",
    ],
    "patient_dob": [
        r"patient\s*(?:d\.?o\.?b\.?|date of birth)\s*[:\-]\s*([0-9]{1,2}[/\-][0-9]{1,2}[/\-][0-9]{2,4})",
    ],
    "subscriber_name": [
        r"subscriber\s*name\s*[:\-]\s*(.+)",
    ],
    "subscriber_dob": [
        r"subscriber\s*(?:d\.?o\.?b\.?|date of birth)\s*[:\-]\s*([0-9]{1,2}[/\-][0-9]{1,2}[/\-][0-9]{2,4})",
    ],
    "pms_subscriber_id": [
        r"\(pms\)\s*subscriber\s*id\s*[:\-]\s*([A-Za-z0-9\-]+)",
        r"(?:pms\s*)?subscriber\s*id\s*[:\-]\s*([A-Za-z0-9\-]+)",
        r"member\s*id\s*[:\-]\s*([A-Za-z0-9\-]+)",
    ],
    "pms_payer": [
        r"\(pms\)\s*payer\s*[:\-]\s*(.+)",
        r"(?:pms\s*)?payer\s*[:\-]\s*(.+)",
        r"insurance(?:\s*carrier|\s*name)?\s*[:\-]\s*(.+)",
    ],
    "appointment_date": [
        r"appointment\s*date\s*[:\-]\s*([0-9]{1,2}[/\-][0-9]{1,2}[/\-][0-9]{2,4})",
    ],
    "provider_name": [
        r"provider\s*name\s*[:\-]\s*(.+)",
    ],
    "location": [
        r"location\s*[:\-]\s*(.+)",
    ],
    "pms_patient_id": [
        r"\(pms\)\s*patient\s*id\s*[:\-]\s*([A-Za-z0-9\-]+)",
        r"(?:pms\s*)?patient\s*id\s*[:\-]\s*([A-Za-z0-9\-]+)",
    ],
}


def has_form_query(args):
    return any(str(args.get(key) or "").strip() for key in FORM_FIELD_KEYS)


# A PDF name cannot keep these. A payer slash is often stored as a colon, or dropped.
_PDF_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|]')


def _pdf_name_part(value):
    text = _PDF_FILENAME_CHARS.sub("", str(value or ""))
    return re.sub(r"\s+", " ", text.strip()).casefold()


def _pdf_stem_matches(stem, patient, payer):
    """Patient at the start, payer at the end. Extra words and a missing hyphen are ok."""
    if not stem.startswith(patient):
        return False
    rest = stem[len(patient):]
    if rest[:1] not in {"", " ", "-"}:
        return False
    rest = rest.lstrip(" -")
    return rest == payer or rest.endswith(" " + payer)


PDF_SOURCE_DENTICON = "denticon"
PDF_SOURCE_METLIFE = "metlife"
PDF_SOURCE_DD_INS = "dd_ins"
PDF_SOURCE_DD_TOOLKIT = "dd_toolkit"
PDF_SOURCE_CHOICES = (
    (PDF_SOURCE_DENTICON, "Other (Denticon)"),
    (PDF_SOURCE_METLIFE, "MetLife"),
    (PDF_SOURCE_DD_INS, "DD INS"),
    (PDF_SOURCE_DD_TOOLKIT, "DD ToolKit"),
)
# Choosing these sources writes this value into (PMS) Payer.
PDF_SOURCE_PAYERS = {
    PDF_SOURCE_METLIFE: "MetLife",
    PDF_SOURCE_DD_INS: "DD INS",
    PDF_SOURCE_DD_TOOLKIT: "DD Toolkit",
}


def pdf_source_from_form(form, page=None):
    """Selected upload format. Empty until the user picks a dropdown value of
    this page (Imagen when page is left out)."""
    raw = ""
    if form is not None and hasattr(form, "get"):
        raw = form.get("pdf_source")
    key = str(raw or "").strip().lower()
    return key if key in dict((page or IMAGEN_PAGE).choices) else ""


def payer_named_on_the_link(form, current_payer):
    """The upload name uses the link payer, not the carrier name written later."""
    if form is not None and "pms_payer_link" in form:
        return form.get("pms_payer_link")
    return current_payer


def upload_pdf_name_error(filename, patient_name, pms_payer):
    """Error when the upload name is not '<Patient Name> - <(PMS) Payer>.pdf'."""
    patient = _pdf_name_part(patient_name)
    payer = _pdf_name_part(pms_payer)
    # The static blank form has neither value. Any PDF can be uploaded there.
    # A patient link fills both, and that file name must match.
    if not patient and not payer:
        return ""
    if not patient or not payer:
        return (
            "Open the patient link before uploading a PDF. "
            "Patient Name and (PMS) Payer are required to check the file."
        )
    expected = f"{str(patient_name).strip()} - {str(pms_payer).strip()}.pdf"
    # Do not split on "/": that character can belong to the payer, not a folder.
    base = str(filename or "").strip()
    if base.lower().endswith(".pdf"):
        base = base[:-4]
    stem = _pdf_name_part(base)
    if _pdf_stem_matches(stem, patient, payer):
        return ""
    return (
        "This PDF does not match the patient on this link. "
        f"Upload {expected}."
    )


def _download_name_part(value, drop_hyphens=False):
    text = _PDF_FILENAME_CHARS.sub("", str(value or ""))
    if drop_hyphens:
        # The ID must stay one piece before -BV/-EV. Hyphens are ignored again
        # when that piece is compared with the saved (PMS) Patient ID.
        text = re.sub(r"[-–—]", "", text)
    return re.sub(r"\s+", " ", text).strip()


def output_pdf_download_name(values, variant="bv", source=""):
    """patient-payer-patient id-BV/EV, so two users do not save the same file.

    DD ToolKit covers several Delta Dental companies, so its files are named
    after the insurance company: "DD of MI" gives "Delta Dental MI".
    """
    values = values or {}
    payer = values.get("pms_payer")
    if source == PDF_SOURCE_DD_TOOLKIT:
        company = re.match(
            r"(?:DD|Delta\s+Dental)\s+(?:of\s+)?(?!tool\s*kit)([A-Za-z]+(?:\s+[A-Za-z]+)*)",
            str(values.get("insurance_company_phone") or "").strip(),
            re.IGNORECASE,
        )
        if company:
            payer = f"Delta Dental {company.group(1)}"
    pieces = [
        _download_name_part(values.get("patient_name")),
        _download_name_part(payer),
        _download_name_part(values.get("pms_patient_id"), drop_hyphens=True),
    ]
    pieces = [piece for piece in pieces if piece]
    ev = str(variant or "bv").lower() == "ev"
    if pieces:
        return "-".join(pieces) + f"-{'EV' if ev else 'BV'}.pdf"
    return "imagen-row-ev.pdf" if ev else "imagen-row.pdf"


def plan_build_download_name(values, source=""):
    """Named like the PDFs, with "Plan Build" in place of BV/EV."""
    name = output_pdf_download_name(values, "bv", source)
    return re.sub(r"(-BV)?\.pdf$", "", name) + "-Plan Build.txt"


def values_from_query(args):
    values = {}
    for key in ALL_FORM_FIELD_KEYS:
        raw = args.get(key)
        if raw is None:
            values[key] = ""
            continue
        text = unquote_plus(str(raw)).strip()
        if key in DATE_FIELD_KEYS:
            text = _format_mmddyyyy(text)
        values[key] = text
    return values


def _format_mmddyyyy(text):
    text = str(text or "").strip()
    iso = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", text)
    if iso:
        year, month, day = (int(part) for part in iso.groups())
        try:
            datetime(year, month, day)
        except ValueError:
            return ""
        return f"{month:02d}/{day:02d}/{year}"
    us = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})", text)
    if us:
        month, day, year = (int(part) for part in us.groups())
        try:
            datetime(year, month, day)
        except ValueError:
            return ""
        return f"{month:02d}/{day:02d}/{year}"
    return ""


def _to_date_input_value(text):
    formatted = _format_mmddyyyy(text)
    match = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", formatted)
    if not match:
        return ""
    month, day, year = match.groups()
    return f"{year}-{month}-{day}"


DATE_FIELD_KEYS = ("appointment_date", "effective_date_of_plan", "date_verified")


def _form_text(form, key):
    """Read one posted field. A plan-note input can follow a hidden copy of the same name."""
    if form is None:
        return ""
    if hasattr(form, "getlist"):
        parts = [str(item or "").strip() for item in form.getlist(key)]
        for part in reversed(parts):
            if part:
                return part
        return ""
    return str(form.get(key) or "").strip()


def values_from_form(form):
    values = {}
    for key in ALL_FORM_FIELD_KEYS:
        text = _form_text(form, key)
        if key in DATE_FIELD_KEYS:
            text = _format_mmddyyyy(text)
        values[key] = text
    source = _form_text(form, "bone_graft_d7953_source").lower()
    values["bone_graft_d7953_source"] = source if source in {"note", "columns"} else ""
    return values


def _clean_extracted(value):
    text = str(value or "").strip()
    text = re.sub(r"\s+", " ", text)
    return text.strip(" |,-")


# Extra PDF labels for the same form column. Longer / more specific labels first.
_PDF_LABEL_ALIASES = {
    # The header value is the next token only: "Plan ID 56910 Group No ...".
    "plan_id": (),
    "group_number": ("Group Number", "Group No"),
    "missing_tooth_clause": (
        "Missing Tooth Clause? Y/N Notes",
        "Missing Tooth Clause? Y/N",
        "Missing Tooth Clause",
    ),
    # History rows are typed. Empty aliases keep PDF notes from matching them.
    "exam": (),
    "prophy": (),
    "bitewings": (),
    "fluoride": (),
    "pano_fmx": (),
    "verified_by": (),
    "date_verified": (),
    # Filled from Benefit Plan Notes, not the form label.
    "preventative_subject_to_annual_max": (),
    "perm_molars_only": (),
    "downgrades_posterior_composites": (),
    "quads_allowed_one_day": (),
    "frequency_d4910_d1110": (),
    "paid_at_prep_or_seat": (),
    # Filled from the Coverage table, not a "Preventative:" label. An empty
    # alias keeps a longer Preventative label from matching this field.
    "preventative": (),
    "basic": (),
    "major": (),
    "endo": (),
    "perio": (),
    "oral_surgery": (),
    "waiting_periods": (),
    "age_limit_fluoride": (),
    "age_limit_sealants": (),
    "periodic_exams": (),
    "periodic_exams_limitations": (),
    "limited_exams": (),
    "limited_exams_limitations": (),
    "fluoride_d1206_limitations": (),
    "sealants_d1351": (),
    "sealants_limitations": (),
    "posterior_composite_d2391": (),
    "posterior_composite_d2391_limitations": (),
    "crown_d2740": (),
    "crown_d2740_limitations": (),
    "buildup_d2950": (),
    "buildup_d2950_limitations": (),
    "endo_d3310": (),
    "endo_d3310_limitations": (),
    "perio_maint": (),
    "perio_maint_limitations": (),
    "srp_d4341": (),
    "srp_d4341_limitations": (),
    "arestin_d4381": (),
    "arestin_d4381_limitations": (),
    "fmd_d4355": (),
    "fmd_d4355_limitations": (),
    "denture_d5110": (),
    "denture_d5110_limitations": (),
    "implant_d6010": (),
    "implant_d6010_limitations": (),
    "abutment_d6057": (),
    "abutment_d6057_limitations": (),
    "implant_crown_d6058": (),
    "implant_crown_d6058_limitations": (),
    "simple_extraction_d7140": (),
    "simple_extraction_d7140_limitations": (),
    "surgical_extraction_d7210": (),
    "surgical_extraction_d7210_limitations": (),
    "bone_graft_d7953": (),
    "bone_graft_d7953_limitations": (),
    "palliative_d9110": (),
    "palliative_d9110_limitations": (),
    "sedation_d9223": (),
    "sedation_d9223_limitations": (),
    "nitrous_d9230": (),
    "nitrous_d9230_limitations": (),
    "nightguard_d9944": (),
    "nightguard_d9944_limitations": (),
    "orthodontics_coverage": (),
    "ortho_age_limits": (),
    "ortho_lifetime_max": (),
    "ortho_deductible": (),
}

_SECTION_LABELS = (
    "Personal Information",
    "Benefit Breakdown",
    "Coverage Percentage & Limitations",
    "Frequencies, Coverage & Limitations",
    "Orthodontics",
    "History",
    "Percentage",
    "Limitations",
)


def _form_labels():
    labels = {}
    for key, label in FORM_FIELDS + OPTIONAL_FORM_FIELDS:
        aliases = _PDF_LABEL_ALIASES.get(key, (label,))
        # Longest label first so "Individual Deductible Remaining" wins over shorter text.
        labels[key] = tuple(sorted(set(aliases), key=len, reverse=True))
    return labels


def _known_label_lines():
    lines = set(_SECTION_LABELS)
    for aliases in _form_labels().values():
        lines.update(aliases)
    return {line.lower() for line in lines}


def _value_on_label_line(line, label):
    """Return the same-line value, '' if the line is only the label, or None.

    Procedure rows such as "Prophy (D1120...)" are not treated as the History
    Prophy column. A period or colon after the label is punctuation, not text.
    """
    if line.lower() == label.lower():
        return ""
    if not line.lower().startswith(label.lower()):
        return None
    rest = line[len(label) :]
    if rest[:1].isalnum():
        return None
    body = rest
    while body and body[0] in ".:–-":
        body = body[1:]
    body = body.lstrip(" \t")
    while body and body[0] in ".:–-":
        body = body[1:].lstrip(" \t")
    if not body:
        return ""
    if body.startswith("("):
        return None
    return body


_PLAN_ID_PATTERN = re.compile(
    r"(?<![A-Za-z])plan\s+id\s*[:#\-–]?\s*([A-Za-z0-9][A-Za-z0-9\-./]*)",
    re.IGNORECASE,
)


_GROUP_NO_PATTERN = re.compile(
    r"(?<![A-Za-z])group\s*no\.?\s*[:#\-–]?\s*([A-Za-z0-9][A-Za-z0-9\-./]*)",
    re.IGNORECASE,
)


def _extract_labeled_value(lines, labels, known_labels):
    for index, raw in enumerate(lines):
        line = raw.strip()
        if not line:
            continue
        for label in labels:
            value = _value_on_label_line(line, label)
            if value is None:
                continue
            if value:
                return _clean_extracted(value)
            for follow in lines[index + 1 :]:
                nxt = follow.strip()
                if not nxt:
                    continue
                if nxt.lower() in known_labels:
                    return ""
                return _clean_extracted(nxt)
    return ""


def extract_fields_from_text(text):
    found = {}
    blob = str(text or "")
    for key, patterns in _FIELD_PATTERNS.items():
        for pattern in patterns:
            match = re.search(pattern, blob, flags=re.IGNORECASE)
            if not match:
                continue
            cleaned = _clean_extracted(match.group(1))
            if cleaned:
                found[key] = cleaned
                break
    lines = blob.splitlines()
    known = _known_label_lines()
    for key, labels in _form_labels().items():
        if found.get(key):
            continue
        cleaned = _extract_labeled_value(lines, labels, known)
        if cleaned:
            found[key] = cleaned
    if not found.get("plan_id"):
        match = _PLAN_ID_PATTERN.search(blob)
        if match:
            cleaned = _clean_extracted(match.group(1))
            if cleaned and cleaned.lower() not in {"group", "no", "number"}:
                found["plan_id"] = cleaned
    if not found.get("group_number"):
        match = _GROUP_NO_PATTERN.search(blob)
        if match:
            cleaned = _clean_extracted(match.group(1))
            if cleaned and cleaned.lower() not in {"name", "no", "number"}:
                found["group_number"] = cleaned
    if not found.get("calendar_or_fiscal_year"):
        anniversary = _anniversary_from_text(blob)
        if anniversary:
            found["calendar_or_fiscal_year"] = anniversary
    if not found.get("annual_max_amount"):
        maximum = _plan_maximum_from_text(blob)
        if maximum:
            found["annual_max_amount"] = maximum
    if not found.get("individual_deductible"):
        deductible = _plan_deductible_from_text(blob)
        if deductible:
            found["individual_deductible"] = deductible
    if not found.get("family_deductible"):
        family_deductible = _plan_deductible_from_text(blob, column="family")
        if family_deductible:
            found["family_deductible"] = family_deductible
    return found


def _word_token(word):
    return str(word.get("text") or "").strip().strip(".:#").lower()


def _plan_id_from_words(words):
    """Read the value to the right of a Plan ID label, stopping before Group."""
    usable = [word for word in words or [] if str(word.get("text") or "").strip()]
    for word in usable:
        if _word_token(word) != "id":
            continue
        plan_word = None
        for other in usable:
            if other is word:
                continue
            if abs(float(other.get("top", 0)) - float(word.get("top", 0))) > 3:
                continue
            if float(other.get("x1", 0)) > float(word.get("x0", 0)) + 2:
                continue
            if plan_word is None or float(other.get("x1", 0)) > float(plan_word.get("x1", 0)):
                plan_word = other
        if plan_word is None or _word_token(plan_word) != "plan":
            continue
        anchor_top = float(word.get("top", 0))
        anchor_x1 = float(word.get("x1", 0))
        right = [
            other
            for other in usable
            if other is not word
            and other is not plan_word
            and abs(float(other.get("top", 0)) - anchor_top) <= 3
            and float(other.get("x0", 0)) >= anchor_x1 - 1
        ]
        right.sort(key=lambda other: float(other.get("x0", 0)))
        for other in right:
            token = _word_token(other)
            if not token or token in {":", "-", "–"}:
                continue
            if token in {"group", "no", "number", "name"}:
                break
            cleaned = _clean_extracted(str(other.get("text") or ""))
            if cleaned:
                return cleaned
    return ""


def _group_no_wrapped_from_words(page_word_lists):
    """Group No value that wraps onto a second line in its own column.

    Denticon prints "Group No 90198-000-00000-" with "00001" under the value.
    The result joins both lines: "90198-000-00000-00001". A hyphen at the end
    of the first line joins with no space; otherwise a space is used. The
    next line must hold nothing left of the value column. Returns "" when the
    value does not wrap, so the usual readers are kept.
    """
    for words in page_word_lists or []:
        usable = [word for word in words or [] if str(word.get("text") or "").strip()]
        rows = _cluster_word_rows(usable)
        for index, row in enumerate(rows):
            row = sorted(row, key=lambda word: float(word.get("x0", 0)))
            label_end = None
            for pos in range(len(row) - 1):
                if _word_token(row[pos]) == "group" and _word_token(row[pos + 1]) in {
                    "no",
                    "number",
                }:
                    label_end = pos + 1
                    break
            if label_end is None:
                continue
            after = row[label_end + 1 :]
            if not after or _word_token(after[0]) in {"name", "group", "no", "number"}:
                continue
            value = [after[0]]
            for word in after[1:]:
                if float(word.get("x0", 0)) - float(value[-1].get("x1", 0)) > 8:
                    break
                value.append(word)
            value_x0 = float(value[0].get("x0", 0))
            next_column = after[len(value)] if len(after) > len(value) else None
            right_limit = (
                float(next_column.get("x0", 0)) - 2
                if next_column is not None
                else float(value[-1].get("x1", 0)) + 60
            )
            if index + 1 >= len(rows):
                continue
            below = rows[index + 1]
            row_top = min(float(word.get("top", 0)) for word in row)
            below_top = min(float(word.get("top", 0)) for word in below)
            if below_top - row_top > 16:
                continue
            # A label left of the value column starts a new row, not a wrap.
            if any(float(word.get("x0", 0)) < value_x0 - 4 for word in below):
                continue
            tail = sorted(
                (
                    word
                    for word in below
                    if value_x0 - 4 <= float(word.get("x0", 0))
                    and float(word.get("x1", 0)) <= right_limit
                ),
                key=lambda word: float(word.get("x0", 0)),
            )
            if not tail or abs(float(tail[0].get("x0", 0)) - value_x0) > 4:
                continue
            first = " ".join(str(word.get("text") or "").strip() for word in value)
            rest = " ".join(str(word.get("text") or "").strip() for word in tail)
            joined = first + rest if first.endswith("-") else first + " " + rest
            cleaned = _clean_extracted(joined)
            if cleaned:
                return cleaned
    return ""


def _group_no_from_words(words):
    """Read the value to the right of, or directly under, a Group No label."""
    usable = [word for word in words or [] if str(word.get("text") or "").strip()]
    for word in usable:
        if _word_token(word) != "no":
            continue
        group_word = None
        for other in usable:
            if other is word:
                continue
            if abs(float(other.get("top", 0)) - float(word.get("top", 0))) > 3:
                continue
            if float(other.get("x1", 0)) > float(word.get("x0", 0)) + 2:
                continue
            if group_word is None or float(other.get("x1", 0)) > float(group_word.get("x1", 0)):
                group_word = other
        if group_word is None or _word_token(group_word) != "group":
            continue
        anchor_top = float(word.get("top", 0))
        anchor_x1 = float(word.get("x1", 0))
        anchor_x0 = float(word.get("x0", 0))
        right = [
            other
            for other in usable
            if other is not word
            and other is not group_word
            and abs(float(other.get("top", 0)) - anchor_top) <= 3
            and float(other.get("x0", 0)) >= anchor_x1 - 1
        ]
        right.sort(key=lambda other: float(other.get("x0", 0)))
        parts = []
        last_x1 = anchor_x1
        for other in right:
            if parts and float(other.get("x0", 0)) - last_x1 > 40:
                break
            token = str(other.get("text") or "").strip()
            if not parts and _word_token(other) in {"name", "group", "no", "number"}:
                break
            parts.append(token)
            last_x1 = float(other.get("x1", 0))
        if not parts:
            below = [
                other
                for other in usable
                if float(other.get("top", 0)) > anchor_top + 3
                and float(other.get("x0", 0)) <= anchor_x1 + 20
                and float(other.get("x1", 0)) >= anchor_x0 - 20
            ]
            below.sort(key=lambda other: float(other.get("top", 0)))
            if below and _word_token(below[0]) not in {"name", "group", "no", "number"}:
                parts = [str(below[0].get("text") or "").strip()]
        cleaned = _clean_extracted(" ".join(parts))
        if cleaned:
            return cleaned
    return ""


def _read_pdf_text_and_words(pdf_bytes):
    import pdfplumber

    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(pdf_bytes)
            tmp_path = tmp.name
        pages = []
        page_word_lists = []
        with pdfplumber.open(tmp_path) as pdf:
            for page in pdf.pages:
                pages.append(page.extract_text() or "")
                words = list(page.extract_words() or [])
                for curve in page.curves or []:
                    x0 = float(curve.get("x0", 0))
                    x1 = float(curve.get("x1", 0))
                    top = float(curve.get("top", 0))
                    bottom = float(curve.get("bottom", top))
                    if not (6 <= x1 - x0 <= 25 and 0 <= bottom - top <= 4 and x0 < 980):
                        continue
                    if any(
                        abs(float(word.get("top", 0)) - top) <= 3
                        and float(word.get("x0", 0)) < x1
                        and float(word.get("x1", 0)) > x0
                        for word in words
                    ):
                        continue
                    words.append(
                        {
                            "text": "-",
                            "x0": x0,
                            "x1": x1,
                            "top": top,
                            "bottom": bottom,
                        }
                    )
                page_word_lists.append(words)
        words = [word for page_words in page_word_lists for word in page_words]
        return "\n".join(pages), words, page_word_lists
    finally:
        if tmp_path and os.path.exists(tmp_path):
            os.remove(tmp_path)


def _column_lines(words, left, right, min_top):
    selected = []
    for word in words:
        x0 = float(word.get("x0", 0))
        top = float(word.get("top", 0))
        if x0 < left - 2 or x0 >= right or top <= min_top + 2:
            continue
        selected.append(word)
    selected.sort(key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0))))
    lines = []
    for word in selected:
        top = float(word.get("top", 0))
        if lines and abs(top - lines[-1][0]) <= 3:
            lines[-1][1].append(word)
            continue
        lines.append([top, [word]])
    result = []
    for top, line_words in lines:
        line_words.sort(key=lambda word: float(word.get("x0", 0)))
        text = " ".join(str(word.get("text") or "").strip() for word in line_words)
        text = re.sub(r"\s+", " ", text).strip(" ,")
        if text:
            result.append((top, text))
    return result


def _looks_like_phone(text):
    compact = re.sub(r"\D", "", text or "")
    return 10 <= len(compact) <= 11 and bool(
        re.search(r"\d{3}[\s.-]\d{3}[\s.-]\d{4}", text or "")
    )


_PO_BOX_LINE_RE = re.compile(r"^p\.?\s*o\.?\s*box\b", re.IGNORECASE)
_CARRIER_ID_LINE_RE = re.compile(r"^id\s*#", re.IGNORECASE)


def _carrier_payer_before_po_box(lines):
    """Carrier lines above the PO Box, without the ID# line, are the payer."""
    payer_lines = []
    for text in lines or []:
        if _PO_BOX_LINE_RE.match(text):
            break
        if _CARRIER_ID_LINE_RE.match(text):
            continue
        payer_lines.append(text)
    if not payer_lines or not any(_PO_BOX_LINE_RE.match(text) for text in lines or []):
        return ""
    return _clean_extracted(" ".join(payer_lines))


def _carrier_column_values(page_word_lists):
    """Carrier column: name before the PO Box, then address and phone.

    The last line, when it is a phone number, is returned on its own.
    """
    for words in page_word_lists or []:
        carrier = None
        employer = None
        for word in words:
            if _word_token(word) != "carrier":
                continue
            for other in words:
                if _word_token(other) != "employer":
                    continue
                same_row = abs(float(other.get("top", 0)) - float(word.get("top", 0))) <= 3
                to_the_right = float(other.get("x0", 0)) > float(word.get("x1", 0))
                if same_row and to_the_right:
                    carrier = word
                    employer = other
                    break
            if carrier:
                break
        if not carrier:
            continue
        left = float(carrier.get("x0", 0))
        right = float(employer.get("x0", 0)) - 8
        lines = _column_lines(words, left, right, float(carrier.get("top", 0)))
        kept = []
        previous_top = float(carrier.get("top", 0))
        for top, text in lines:
            if kept and top - previous_top > 28:
                break
            lowered = text.lower()
            if lowered.startswith(("annv", "fees", "benefits", "missing tooth")):
                break
            kept.append(text)
            previous_top = top
        if len(kept) < 3:
            continue
        body = kept[2:]
        phone = body[-1] if body and _looks_like_phone(body[-1]) else ""
        address_lines = body[:-1] if phone else body
        address = _clean_extracted(", ".join(address_lines))
        phone = _clean_extracted(phone)
        payer = _carrier_payer_before_po_box(kept)
        if address or phone or payer:
            return {
                "insurance_mailing_address": address,
                "carrier_phone": phone,
                "pms_payer": payer,
            }
    return {}


def _payer_names_match(left, right):
    def normalize(value):
        return re.sub(r"\s+", " ", str(value or "").strip()).casefold()

    return bool(normalize(left)) and normalize(left) == normalize(right)


def pms_payer_pdf_notice(link_value, pdf_value, source):
    """Message when a Denticon PDF payer differs from the link payer."""
    if source != PDF_SOURCE_DENTICON:
        return ""
    link_value = str(link_value or "").strip()
    pdf_value = str(pdf_value or "").strip()
    if not link_value or not pdf_value or _payer_names_match(link_value, pdf_value):
        return ""
    return f"{link_value} insurance is different from actual pdf data"


def _group_name_from_employer(page_word_lists):
    """Group Name from the last Employer-column line, text before '$' without '-'."""
    for words in page_word_lists or []:
        employer = None
        for word in words:
            if _word_token(word) != "employer":
                continue
            employer = word
            break
        if not employer:
            continue
        left = float(employer.get("x0", 0))
        lines = _column_lines(words, left, 10000, float(employer.get("top", 0)))
        kept = []
        previous_top = float(employer.get("top", 0))
        for top, text in lines:
            if kept and top - previous_top > 28:
                break
            lowered = text.lower()
            if lowered.startswith(("annv", "term", "fees", "benefits")):
                break
            kept.append(text)
            previous_top = top
        chosen = ""
        for text in kept:
            if "$" in text:
                chosen = text
        if not chosen:
            continue
        before = chosen.split("$", 1)[0]
        before = before.replace("-", "").replace("–", "").replace("—", "")
        name = _clean_extracted(before)
        if name:
            return name
    return ""


_ANNIVERSARY_RE = re.compile(
    r"annv\.?\s*dt\.?\s*\(\s*m\s*/\s*d\s*\)\s*(\d{1,2}\s*/\s*\d{1,2})",
    re.IGNORECASE,
)


def _anniversary_year_label(month_day):
    """Turn an Annv.Dt.(M/D) value into MM/DD- previous MM/DD."""
    match = re.fullmatch(r"(\d{1,2})\s*/\s*(\d{1,2})", str(month_day or "").strip())
    if not match:
        return ""
    month, day = (int(part) for part in match.groups())
    year = 2024 if (month, day) == (2, 29) else 2023
    try:
        current = datetime(year, month, day)
    except ValueError:
        return ""
    previous = current - timedelta(days=1)
    return f"{current:%m/%d} - {previous:%m/%d}"


def _anniversary_from_text(text):
    match = _ANNIVERSARY_RE.search(str(text or ""))
    if not match:
        return ""
    return _anniversary_year_label(match.group(1))


_MONEY_AMOUNT = r"\$[\d,]+(?:\.\d{2})?"
_PLAN_ROW_AMOUNT_RE = {
    "maximum": re.compile(
        rf"plan\s+maximum\s+({_MONEY_AMOUNT})(?:\s+({_MONEY_AMOUNT}))?",
        re.IGNORECASE,
    ),
    "deductible": re.compile(
        rf"plan\s+deductible\s+({_MONEY_AMOUNT})(?:\s+({_MONEY_AMOUNT}))?",
        re.IGNORECASE,
    ),
}


def _plan_row_amount_from_text(text, row_label, column="individual"):
    pattern = _PLAN_ROW_AMOUNT_RE.get(row_label)
    if not pattern:
        return ""
    match = pattern.search(str(text or ""))
    if not match:
        return ""
    value = match.group(2) if column == "family" else match.group(1)
    return _clean_extracted(value)


def _plan_row_amount_from_words(page_word_lists, row_label, column="individual"):
    """Amount under Individual or Family on a Plan Maximum or Plan Deductible row."""
    for words in page_word_lists or []:
        column_x = None
        for word in words:
            if _word_token(word) == column:
                column_x = float(word.get("x0", 0))
                break
        for word in words:
            if _word_token(word) != row_label:
                continue
            top = float(word.get("top", 0))
            left = [
                other
                for other in words
                if abs(float(other.get("top", 0)) - top) <= 3
                and float(other.get("x1", 0)) <= float(word.get("x0", 0)) + 2
            ]
            left.sort(key=lambda other: float(other.get("x1", 0)))
            if not left or _word_token(left[-1]) != "plan":
                continue
            amounts = [
                other
                for other in words
                if abs(float(other.get("top", 0)) - top) <= 3
                and float(other.get("x0", 0)) >= float(word.get("x1", 0)) - 1
                and re.search(r"\$[\d,]+", str(other.get("text") or ""))
            ]
            amounts.sort(key=lambda other: float(other.get("x0", 0)))
            if not amounts:
                continue
            if column_x is not None:
                chosen = min(
                    amounts,
                    key=lambda other: abs(float(other.get("x0", 0)) - column_x),
                )
            else:
                chosen = amounts[-1] if column == "family" and len(amounts) > 1 else amounts[0]
            return _clean_extracted(str(chosen.get("text") or ""))
    return ""


def _plan_maximum_from_text(text):
    return _plan_row_amount_from_text(text, "maximum")


def _plan_maximum_from_words(page_word_lists):
    return _plan_row_amount_from_words(page_word_lists, "maximum")


def _plan_ortho_maximum_from_words(page_word_lists, column="individual"):
    """Individual or Family amount on the Plan Ortho Maximum row."""
    for words in page_word_lists or []:
        column_x = None
        for word in words:
            if _word_token(word) == column:
                column_x = float(word.get("x0", 0))
                break
        for word in words:
            if _word_token(word) != "maximum":
                continue
            top = float(word.get("top", 0))
            left = [
                other
                for other in words
                if abs(float(other.get("top", 0)) - top) <= 3
                and float(other.get("x1", 0)) <= float(word.get("x0", 0)) + 2
            ]
            left.sort(key=lambda other: float(other.get("x1", 0)))
            tokens = [_word_token(other) for other in left]
            if len(tokens) < 2 or tokens[-1] != "ortho" or tokens[-2] != "plan":
                continue
            amounts = [
                other
                for other in words
                if abs(float(other.get("top", 0)) - top) <= 3
                and float(other.get("x0", 0)) >= float(word.get("x1", 0)) - 1
                and re.search(r"\$[\d,]+", str(other.get("text") or ""))
            ]
            amounts.sort(key=lambda other: float(other.get("x0", 0)))
            if not amounts:
                continue
            if column_x is not None:
                chosen = min(
                    amounts,
                    key=lambda other: abs(float(other.get("x0", 0)) - column_x),
                )
            else:
                chosen = amounts[-1] if column == "family" and len(amounts) > 1 else amounts[0]
            return _clean_extracted(str(chosen.get("text") or ""))
    return ""


def _plan_deductible_from_text(text, column="individual"):
    return _plan_row_amount_from_text(text, "deductible", column)


def _plan_deductible_from_words(page_word_lists, column="individual"):
    return _plan_row_amount_from_words(page_word_lists, "deductible", column)


def _cluster_word_rows(words, tolerance=3):
    rows = []
    ordered = sorted(
        (word for word in words or [] if str(word.get("text") or "").strip()),
        key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0))),
    )
    for word in ordered:
        top = float(word.get("top", 0))
        if rows and top - rows[-1][0] <= tolerance:
            rows[-1][1].append(word)
        else:
            rows.append([top, [word]])
    return [row for _top, row in rows]


_PROCEDURE_CODE_ROW = re.compile(r"^(?:\*\s*)?D\d{4}\b", re.IGNORECASE)


def _deductible_applies_categories(page_word_lists):
    """Category names on Coverage rows whose Ded. Waived value is NO."""
    return ", ".join(
        row["name"]
        for row in _coverage_table_rows(page_word_lists)
        if row["waived"] == "no"
    )


def _coverage_percent_for_category(page_word_lists, category):
    """%Coverage on the Coverage row whose Category matches exactly."""
    target = str(category or "").strip().lower()
    if not target:
        return ""
    for row in _coverage_table_rows(page_word_lists):
        if row["name"].lower() == target and row["coverage"]:
            return row["coverage"]
    return ""


_SEE_PLAN_NOTES_RE = re.compile(
    r"other\s*[-–—]\s*see\s+plan\s+notes",
    re.IGNORECASE,
)


def _limitation_text_for_form(value):
    """Keep a frequency limitation, unless it only points at plan notes.

    "Other - See plan notes" is not copied in. The form field stays empty
    so the user can type the note. Every other frequency is kept as written.
    """
    text = _clean_extracted(value)
    if _SEE_PLAN_NOTES_RE.fullmatch(text):
        return ""
    return text


def _frequency_column_text(row, frequency_x0, frequency_x1):
    words = [
        word
        for word in row
        if frequency_x0 - 2 <= float(word.get("x0", 0)) < frequency_x1 - 2
    ]
    words.sort(key=lambda word: float(word.get("x0", 0)))
    return " ".join(str(word.get("text") or "").strip() for word in words)


def _row_waived_flag(row, waived_x0):
    flags = [
        word
        for word in row
        if _word_token(word) in {"yes", "no"}
        and waived_x0 - 4 <= float(word.get("x0", 0)) <= waived_x0 + 30
    ]
    if not flags:
        return ""
    flags.sort(key=lambda word: float(word.get("x0", 0)))
    return _word_token(flags[0])


def _row_category_name(row, waived_x0):
    category_words = [
        word
        for word in row
        if float(word.get("x0", 0)) < waived_x0 - 6
        and _word_token(word) not in {"yes", "no"}
    ]
    category_words.sort(key=lambda word: float(word.get("x0", 0)))
    return _clean_extracted(
        " ".join(str(word.get("text") or "").strip() for word in category_words)
    )


def _deductible_waived_for_category(page_word_lists, category):
    """Ded. Waived YES/NO on the Coverage row whose Category matches exactly."""
    target = str(category or "").strip().lower()
    if not target:
        return ""
    for row in _coverage_table_rows(page_word_lists):
        if row["name"].lower() == target:
            return row["waived"]
    return ""


def _ortho_deductible_text(page_word_lists):
    """Ded. Waived value on the Coverage row whose Category is exactly Orthodontics."""
    flag = _deductible_waived_for_category(page_word_lists, "Orthodontics")
    if flag in {"yes", "no"}:
        return flag.upper()
    return ""


def _is_coverage_footer_row(row):
    tokens = {_word_token(word) for word in row}
    if tokens & {"printed", "planetdds", "page"}:
        return True
    blob = " ".join(str(word.get("text") or "") for word in row)
    return bool(re.search(r"\(c\)|©", blob))


def _is_coverage_noise_row(row):
    """Page footer lines that sit between coverage rows and are not data."""
    if _is_coverage_footer_row(row):
        return True
    return "insurance plan" in _joined_row_text(row).lower()


def _coverage_table_rows(page_word_lists):
    """One record per Coverage category, including wrapped name and frequency lines.

    Pre-Auth Required is optional. When that column is present, Waived sits on
    the next line. When it is absent, Waived stays on the Category line.
    A wrapped name such as Dentures/Partials stays on that category.
    """
    collecting = False
    waived_x0 = None
    frequency_x0 = None
    frequency_x1 = None
    coverage_x0 = None
    coverage_x1 = None
    age_x0 = None
    age_x1 = None
    waiting_x0 = None
    current = None
    found = []

    def finish(record):
        name = _clean_extracted(record["name"])
        if not name or _PROCEDURE_CODE_ROW.match(name):
            return
        found.append(
            {
                "name": name,
                "coverage": _clean_extracted(record["coverage"]),
                "frequency": _clean_extracted(" ".join(record["frequency_parts"])),
                "waived": record["waived"],
                "age_max": _clean_extracted(record["age_max"]),
                "waiting": record["waiting"],
            }
        )

    def close_current():
        nonlocal current
        if current:
            finish(current)
        current = None

    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and ("waived" in tokens or "ded" in tokens):
                close_current()
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                waived_word = next(
                    (word for word in row if _word_token(word) == "waived"),
                    None,
                )
                anchor = ded or waived_word
                waived_x0 = float(anchor.get("x0", 0))
                coverage = next(
                    (word for word in row if "coverage" in _word_token(word)),
                    None,
                )
                frequency = next(
                    (word for word in row if _word_token(word) == "frequency"),
                    None,
                )
                ages = [word for word in row if _word_token(word) == "age"]
                waiting = next(
                    (word for word in row if _word_token(word) == "waiting"),
                    None,
                )
                coverage_x0 = float(coverage.get("x0", 0)) if coverage is not None else None
                frequency_x0 = float(frequency.get("x0", 0)) if frequency is not None else None
                coverage_x1 = frequency_x0
                frequency_x1 = (
                    min(float(word.get("x0", 0)) for word in ages) if ages else None
                )
                age_x0 = max(float(word.get("x0", 0)) for word in ages) if ages else None
                age_x1 = float(waiting.get("x0", 0)) if waiting is not None else None
                waiting_x0 = age_x1
                continue
            if not collecting or waived_x0 is None:
                continue
            if frequency_x0 is not None and frequency_x1 is None:
                frequency_x1 = frequency_x0 + 90
            section_end = (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            )
            code_header = "code" in tokens and "frequency" in tokens and (
                "waived" in tokens or "ded" in tokens
            )
            if section_end or code_header or _is_coverage_noise_row(row):
                close_current()
                if section_end:
                    collecting = False
                continue
            if _row_waived_flag(row, waived_x0):
                close_current()
                name = _row_category_name(row, waived_x0)
                if not name or _PROCEDURE_CODE_ROW.match(name):
                    continue
                frequency_text = ""
                if frequency_x0 is not None:
                    frequency_text = _frequency_column_text(
                        row, frequency_x0, frequency_x1 or frequency_x0 + 90
                    )
                coverage_text = ""
                if coverage_x0 is not None:
                    right = coverage_x1 if coverage_x1 is not None else coverage_x0 + 50
                    amounts = [
                        word
                        for word in row
                        if coverage_x0 - 8 <= float(word.get("x0", 0)) < right - 2
                    ]
                    amounts.sort(key=lambda word: float(word.get("x0", 0)))
                    if amounts:
                        coverage_text = str(amounts[0].get("text") or "")
                age_text = ""
                if age_x0 is not None:
                    right = age_x1 if age_x1 is not None else age_x0 + 90
                    amounts = [
                        word
                        for word in row
                        if age_x0 - 2 <= float(word.get("x0", 0)) < right - 2
                    ]
                    amounts.sort(key=lambda word: float(word.get("x0", 0)))
                    if amounts:
                        age_text = " ".join(
                            str(word.get("text") or "").strip() for word in amounts
                        )
                waiting_value = ""
                if waiting_x0 is not None:
                    months = [
                        word
                        for word in row
                        if float(word.get("x0", 0)) >= waiting_x0 - 8
                        and re.fullmatch(r"\d+", str(word.get("text") or "").strip())
                    ]
                    if months:
                        months.sort(key=lambda word: float(word.get("x0", 0)))
                        waiting_value = str(months[-1].get("text") or "").strip()
                current = {
                    "name": name,
                    "coverage": coverage_text,
                    "frequency_parts": [frequency_text] if frequency_text else [],
                    "waived": _row_waived_flag(row, waived_x0),
                    "age_max": age_text,
                    "waiting": waiting_value,
                }
                continue
            if current is not None:
                extra_name = _row_category_name(row, waived_x0)
                if extra_name:
                    current["name"] = f"{current['name']} {extra_name}"
                if frequency_x0 is not None:
                    extra = _frequency_column_text(
                        row, frequency_x0, frequency_x1 or frequency_x0 + 90
                    )
                    if extra:
                        current["frequency_parts"].append(extra)
    close_current()
    return found


def _coverage_frequencies(page_word_lists):
    """(category, Frequency Limitation text) for each Coverage category row."""
    return [
        (row["name"], row["frequency"])
        for row in _coverage_table_rows(page_word_lists)
    ]


def _procedure_code_frequency(page_word_lists, code):
    """Frequency Limitation for one procedure-code row, including wrapped lines.

    Returns None when that code is not in the PDF. An empty string means the
    row is present and its Frequency Limitation is blank.
    """
    code_re = re.compile(rf"^(?:\*\s*)?{re.escape(code)}\b", re.IGNORECASE)
    collecting = False
    waived_x0 = None
    frequency_x0 = None
    frequency_x1 = None
    parts = None

    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            is_table_header = ("waived" in tokens or "ded" in tokens) and (
                "category" in tokens or ("code" in tokens and "frequency" in tokens)
            )
            if is_table_header:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                waived_word = next(
                    (word for word in row if _word_token(word) == "waived"),
                    None,
                )
                anchor = ded or waived_word
                waived_x0 = float(anchor.get("x0", 0))
                frequency = next(
                    (word for word in row if _word_token(word) == "frequency"),
                    None,
                )
                ages = [word for word in row if _word_token(word) == "age"]
                if frequency is not None:
                    frequency_x0 = float(frequency.get("x0", 0))
                if ages:
                    frequency_x1 = min(float(word.get("x0", 0)) for word in ages)
                continue
            if not collecting or waived_x0 is None or frequency_x0 is None:
                continue
            if frequency_x1 is None:
                frequency_x1 = frequency_x0 + 90
            section_end = (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            )
            if section_end or _is_coverage_footer_row(row):
                if parts is not None:
                    return _clean_extracted(" ".join(parts))
                if section_end:
                    collecting = False
                continue
            if _row_waived_flag(row, waived_x0):
                if parts is not None:
                    return _clean_extracted(" ".join(parts))
                name = _row_category_name(row, waived_x0)
                if code_re.match(name):
                    text = _frequency_column_text(row, frequency_x0, frequency_x1)
                    parts = [text] if text else []
                continue
            if parts is not None:
                extra = _frequency_column_text(row, frequency_x0, frequency_x1)
                if extra:
                    parts.append(extra)
    if parts is not None:
        return _clean_extracted(" ".join(parts))
    return None


def _procedure_code_coverage(page_word_lists, code):
    """%Coverage for one procedure-code row.

    Returns None when that code is not in the PDF. An empty string means the
    row is present and its %Coverage is blank.
    """
    code_re = re.compile(rf"^(?:\*\s*)?{re.escape(code)}\b", re.IGNORECASE)
    collecting = False
    waived_x0 = None
    coverage_x0 = None
    coverage_x1 = None
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            is_table_header = ("waived" in tokens or "ded" in tokens) and (
                "category" in tokens or ("code" in tokens and "frequency" in tokens)
            )
            if is_table_header:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                waived_word = next(
                    (word for word in row if _word_token(word) == "waived"),
                    None,
                )
                anchor = ded or waived_word
                waived_x0 = float(anchor.get("x0", 0))
                coverage = next(
                    (word for word in row if "coverage" in _word_token(word)),
                    None,
                )
                frequency = next(
                    (word for word in row if _word_token(word) == "frequency"),
                    None,
                )
                if coverage is not None:
                    coverage_x0 = float(coverage.get("x0", 0))
                if frequency is not None:
                    coverage_x1 = float(frequency.get("x0", 0))
                continue
            if not collecting or waived_x0 is None or coverage_x0 is None:
                continue
            if not _row_waived_flag(row, waived_x0):
                continue
            name = _row_category_name(row, waived_x0)
            if not code_re.match(name):
                continue
            right_edge = coverage_x1 if coverage_x1 is not None else coverage_x0 + 50
            amounts = [
                word
                for word in row
                if coverage_x0 - 8 <= float(word.get("x0", 0)) < right_edge - 2
            ]
            amounts.sort(key=lambda word: float(word.get("x0", 0)))
            if not amounts:
                return ""
            return _clean_extracted(str(amounts[0].get("text") or ""))
    return None


def _age_limitation_max_for_category(page_word_lists, category):
    """Age Limitation (Max) on the Coverage row whose Category matches exactly.

    The header is two Age Limitation columns. The right-hand one is Max,
    and it ends where Waiting Period begins.
    """
    target = str(category or "").strip().lower()
    if not target:
        return ""
    for row in _coverage_table_rows(page_word_lists):
        if row["name"].lower() == target:
            return row["age_max"]
    return ""


def _display_age_limit(value, zero_label="No Age Limit"):
    """A max age of 0 is replaced. Orthodontics uses No Age Limit."""
    text = _clean_extracted(value)
    if text == "0":
        return zero_label
    return text


def _coverage_amount_is_positive(value):
    text = _clean_extracted(value)
    if not text or text.lower() == "not covered":
        return False
    bare = text[:-1].strip() if text.endswith("%") else text
    bare = bare.replace(",", "").replace("$", "")
    try:
        return float(bare) > 0
    except ValueError:
        return False


def _age_limit_with_coverage(age_value, coverage_value):
    """Age max 0 is No Age Limit when that row's %Coverage is above 0.

    A max of 0 with no coverage, or coverage of 0, stays Not Covered.
    """
    text = _clean_extracted(age_value)
    if text != "0":
        return text
    if _coverage_amount_is_positive(coverage_value):
        return "No Age Limit"
    return "Not Covered"


# Percentage cells filled from a Category row's %Coverage column.
_COVERAGE_PERCENT_KEYS = (
    "preventative",
    "basic",
    "major",
    "endo",
    "perio",
    "oral_surgery",
    "periodic_exams",
    "limited_exams",
    "fmx_pano_frequency",
    "pas_d0220",
    "bitewings_d0274",
    "prophy_coverage",
    "fluoride_d1206",
    "sealants_d1351",
    "posterior_composite_d2391",
    "crown_d2740",
    "buildup_d2950",
    "endo_d3310",
    "perio_maint",
    "srp_d4341",
    "arestin_d4381",
    "fmd_d4355",
    "denture_d5110",
    "implant_d6010",
    "abutment_d6057",
    "implant_crown_d6058",
    "simple_extraction_d7140",
    "surgical_extraction_d7210",
    "palliative_d9110",
    "sedation_d9223",
    "nitrous_d9230",
    "nightguard_d9944",
    "orthodontics_coverage",
)
# These follow the Orthodontics %Coverage value. A coverage of 0 is Not Covered,
# and these details are Not Covered with it.
_ORTHO_DETAIL_KEYS = (
    "ortho_age_limits",
    "ortho_lifetime_max",
    "ortho_ltm_remaining",
    "ortho_deductible",
)


def _display_coverage(value):
    """A category coverage of 0 means the benefit is not covered."""
    if str(value or "").strip() == "-":
        # No percentage in the PDF (DD INS); cleaning would drop the dash.
        return "-"
    text = _clean_extracted(value)
    bare = text[:-1].strip() if text.endswith("%") else text
    if bare == "0":
        return "Not Covered"
    return text


def _orthodontics_not_covered(value):
    return _display_coverage(value) == "Not Covered"


def _frequency_limitation_for_category(page_word_lists, category):
    """Frequency Limitation text for one Coverage category, including wrapped lines."""
    target = str(category or "").strip().lower()
    if not target:
        return ""
    for name, text in _coverage_frequencies(page_word_lists):
        if name.lower() == target:
            return text
    return ""


def _joined_row_text(row):
    words = sorted(row, key=lambda word: float(word.get("x0", 0)))
    return " ".join(
        str(word.get("text") or "").strip()
        for word in words
        if str(word.get("text") or "").strip()
    )


_FLUORIDE_PLAN_NOTE_RE = re.compile(
    r"^fluoride\s*\(\s*d1206\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_SEALANTS_PLAN_NOTE_RE = re.compile(
    r"^sealants\s*\(\s*d1351\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_NIGHTGUARD_PLAN_NOTE_RE = re.compile(
    r"^night\s*/\s*occlusal\s+guard\s*\(\s*d9944\s*/\s*d9945\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_NITROUS_PLAN_NOTE_RE = re.compile(
    r"^nitrous\s*\(\s*d9230\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_PERIO_MAINT_PLAN_NOTE_RE = re.compile(
    r"^perio\s+maintenance\s*\(\s*d4910\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_ARESTIN_PLAN_NOTE_RE = re.compile(
    r"^arestin\s*\(\s*d4381\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_EXAMS_PLAN_NOTE_RE = re.compile(
    r"^exams\s*\(\s*d0120\s*/\s*d0140\s*/\s*d0150\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_DEDUCTIBLE_APPLIES_NOTE_RE = re.compile(
    r"^deductible\s+applies\s+to\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_MAX_APPLIES_PREVENTATIVE_NOTE_RE = re.compile(
    r"^does\s+max\s+apply\s+to\s+preventative\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_WAITING_PERIOD_APPLIES_NOTE_RE = re.compile(
    r"^waiting\s+period\s+applies(?:\s+to\b)?\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_PERM_MOLARS_NOTE_RE = re.compile(
    r"^sealants\s*\(\s*d1351\s*\)\s*perm\s+molars\s+only\s*\?\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_FILLINGS_DOWNGRADE_NOTE_RE = re.compile(
    r"^fillings\s+downgrade\s*\(\s*d2391\s*\)\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_QUADS_ONE_DAY_NOTE_RE = re.compile(
    r"^srp\s*\(\s*d4341\s*/\s*d4342\s*\)\s*how\s+many\s+quads\s+allowed\s+in\s+one\s+day\s*\?\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_D4910_COMBINED_NOTE_RE = re.compile(
    r"^(?:frequency\s+of\s+)?d4910\s+combined\s+with\s+d1110\s*\?\s*:?\s*(.*)$",
    re.IGNORECASE,
)
_PREP_OR_SEAT_NOTE_RE = re.compile(
    r"^paid\s+on\s+prep\s+or\s+seat\s+date\s*\?\s*:?\s*(.*)$",
    re.IGNORECASE,
)
# "D7953: ...", "D7953 Bone Graft: ...", or "D7953 - ..."
_BONE_GRAFT_NOTE_RE = re.compile(
    r"^d7953\b[^:\n]*:\s*(.*)$",
    re.IGNORECASE,
)
_BONE_GRAFT_NOTE_DASH_RE = re.compile(
    r"^d7953\b\s*[-–—]\s*(.*)$",
    re.IGNORECASE,
)


def _is_note_continuation(text):
    """A wrapped note line, not the next Benefit Plan Notes heading."""
    words = text.split()
    if not words:
        return False
    first = words[0]
    if first[:1].islower():
        return True
    return first.casefold() in {
        "a",
        "an",
        "and",
        "at",
        "by",
        "for",
        "from",
        "in",
        "of",
        "on",
        "or",
        "over",
        "per",
        "the",
        "to",
        "under",
        "with",
    }


def _benefit_plan_note(page_word_lists, label_re):
    """Text after one labeled line inside Benefit Plan Notes."""
    in_notes = False
    found = False
    parts = []
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            text = re.sub(r"\s+", " ", _joined_row_text(row)).strip()
            if not text:
                continue
            if not found and re.match(r"^benefit plan notes\b", text, re.IGNORECASE):
                in_notes = True
                continue
            if not in_notes:
                continue
            if not found:
                match = label_re.match(text)
                if not match:
                    continue
                found = True
                value = _clean_extracted(match.group(1))
                if value:
                    parts.append(value)
                continue
            if ":" in text or not _is_note_continuation(text):
                return _clean_extracted(" ".join(parts))
            parts.append(text)
        if found:
            break
    if not found:
        return ""
    return _clean_extracted(" ".join(parts))


def _fluoride_benefit_plan_note(page_word_lists):
    """Note text for Fluoride (D1206) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _FLUORIDE_PLAN_NOTE_RE)


def _sealants_benefit_plan_note(page_word_lists):
    """Note text for Sealants (D1351) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _SEALANTS_PLAN_NOTE_RE)


def _nightguard_benefit_plan_note(page_word_lists):
    """Note text for Night/Occlusal Guard (D9944/D9945) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _NIGHTGUARD_PLAN_NOTE_RE)


def _nitrous_benefit_plan_note(page_word_lists):
    """Note text for Nitrous (D9230) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _NITROUS_PLAN_NOTE_RE)


def _perio_maint_benefit_plan_note(page_word_lists):
    """Note text for Perio Maintenance (D4910) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _PERIO_MAINT_PLAN_NOTE_RE)


def _arestin_benefit_plan_note(page_word_lists):
    """Note text for Arestin (D4381) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _ARESTIN_PLAN_NOTE_RE)


def _exams_benefit_plan_note(page_word_lists):
    """Note text for Exams (D0120/D0140/D0150) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _EXAMS_PLAN_NOTE_RE)


def _deductible_applies_note(page_word_lists):
    """Note text for Deductible Applies to: under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _DEDUCTIBLE_APPLIES_NOTE_RE)


def _max_applies_preventative_note(page_word_lists):
    """Note text for Does Max Apply to Preventative: under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _MAX_APPLIES_PREVENTATIVE_NOTE_RE)


def _waiting_period_applies_note(page_word_lists):
    """Note text for Waiting Period Applies: (or Applies to:) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _WAITING_PERIOD_APPLIES_NOTE_RE)


def _perm_molars_note(page_word_lists):
    """Note text for Sealants (D1351) Perm Molars only? under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _PERM_MOLARS_NOTE_RE)


def _fillings_downgrade_note(page_word_lists):
    """Note text for Fillings Downgrade(D2391) under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _FILLINGS_DOWNGRADE_NOTE_RE)


def _quads_one_day_note(page_word_lists):
    """Note text for SRP (D4341/D4342) How many quads allowed in one day?."""
    return _benefit_plan_note(page_word_lists, _QUADS_ONE_DAY_NOTE_RE)


def _d4910_combined_note(page_word_lists):
    """Note text for D4910 combined with D1110? under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _D4910_COMBINED_NOTE_RE)


def _prep_or_seat_note(page_word_lists):
    """Note text for Paid on Prep or Seat Date? under Benefit Plan Notes."""
    return _benefit_plan_note(page_word_lists, _PREP_OR_SEAT_NOTE_RE)


def _bone_graft_note(page_word_lists):
    """Note text for a Benefit Plan Notes line that starts with D7953."""
    noted = _benefit_plan_note(page_word_lists, _BONE_GRAFT_NOTE_RE)
    if noted:
        return noted
    return _benefit_plan_note(page_word_lists, _BONE_GRAFT_NOTE_DASH_RE)


def _plan_note_categories(page_word_lists):
    """Categories whose Frequency Limitation is exactly "Other - See plan notes"."""
    return [
        name
        for name, text in _coverage_frequencies(page_word_lists)
        if _SEE_PLAN_NOTES_RE.fullmatch(text)
    ]


def plan_note_form_fields(page_word_lists):
    """Text fields for output-PDF rows whose frequency says to see the plan notes.

    Categories that are not on the output PDF are skipped. A row already filled
    from Benefit Plan Notes does not get a text field. A %Coverage of 0, shown
    as Not Covered, does not get a frequency text field either.
    """
    entries = []
    seen = set()
    used_fields = set()
    filled_from_benefit_notes = {
        "preventive: fluoride": _fluoride_benefit_plan_note(page_word_lists),
        "preventive: sealant": _sealants_benefit_plan_note(page_word_lists),
        "adjunct: nightguards": _nightguard_benefit_plan_note(page_word_lists),
        "adjunct: conscious sedation": _nitrous_benefit_plan_note(page_word_lists),
        "periodontics: perio maintenance": _perio_maint_benefit_plan_note(page_word_lists),
        "periodontics: arestin": _arestin_benefit_plan_note(page_word_lists),
        "diagnostic: limited exam": _exams_benefit_plan_note(page_word_lists),
    }
    for name in _plan_note_categories(page_word_lists):
        if filled_from_benefit_notes.get(name.lower()):
            continue
        key = name.lower()
        if key in seen:
            continue
        seen.add(key)
        if key in _PLAN_NOTE_NO_TEXT_FIELD:
            continue
        target = _PLAN_NOTE_TARGETS.get(key)
        if not target:
            continue
        field, label = target
        if field in used_fields:
            continue
        coverage = _coverage_percent_for_category(page_word_lists, name)
        if _display_coverage(coverage) == "Not Covered":
            continue
        used_fields.add(field)
        entries.append({"category": name, "field": field, "label": label})
    # A Benefit Plan Note or a real Frequency Limitation fills the row.
    # Anything else asks for the limitation in a text field.
    graft_frequency = _procedure_code_frequency(page_word_lists, "D7953")
    graft_limit = _limitation_text_for_form(graft_frequency) if graft_frequency else ""
    if (
        not _bone_graft_note(page_word_lists)
        and not graft_limit
        and "bone_graft_d7953_limitations" not in used_fields
    ):
        entries.append(
            {
                "category": "D7953 Bone Graft",
                "field": "bone_graft_d7953_limitations",
                "label": "D7953 Bone Graft Limitations",
            }
        )
    # Percentage is asked for whenever the %Coverage column does not supply it,
    # including when the D7953 row is missing.
    graft_coverage = _procedure_code_coverage(page_word_lists, "D7953")
    if not graft_coverage and "bone_graft_d7953" not in used_fields:
        entries.append(
            {
                "category": "D7953 Bone Graft Percentage",
                "field": "bone_graft_d7953",
                "label": "D7953 Bone Graft Percentage",
            }
        )
    return entries


def apply_plan_notes_from_form(values, form):
    """Copy typed plan notes onto the verification rows they belong to."""
    import json

    values = dict(values or {})
    raw = ""
    if form is not None:
        getter = form.get if hasattr(form, "get") else None
        raw = getter("plan_note_manifest") if getter else ""
        raw = raw or ""
    try:
        manifest = json.loads(raw) if raw else []
    except (TypeError, ValueError):
        manifest = []
    if not isinstance(manifest, list):
        manifest = []
    extras = []
    for item in manifest:
        if not isinstance(item, dict):
            continue
        field = str(item.get("field") or "").strip()
        category = str(item.get("category") or "").strip()
        if not field or not category:
            continue
        text = _form_text(form, field)
        target = _PLAN_NOTE_TARGETS.get(category.lower())
        if target:
            values[target[0]] = text
        elif text:
            extras.append({"category": category, "value": text})
    values["_extra_plan_notes"] = extras
    raw_manual = ""
    if form is not None and hasattr(form, "get"):
        raw_manual = form.get("manual_fields") or ""
    try:
        parsed_manual = json.loads(raw_manual) if raw_manual else []
    except (TypeError, ValueError):
        parsed_manual = []
    if not isinstance(parsed_manual, list):
        parsed_manual = []
    values["_manual_fields"] = [
        str(item).strip() for item in parsed_manual if str(item).strip()
    ]
    return values


def _waiting_period_entries(page_word_lists):
    """Category rows whose Waiting Period (Months) is greater than zero.

    Each match is "<Category> - <months> (Months)".
    """
    entries = []
    for row in _coverage_table_rows(page_word_lists):
        if not re.fullmatch(r"\d+", row["waiting"] or ""):
            continue
        value = int(row["waiting"])
        if value <= 0:
            continue
        entries.append(f"{row['name']} - {value} (Months)")
    return ", ".join(entries)


def _anniversary_from_words(page_word_lists):
    for words in page_word_lists or []:
        for word in words:
            if not re.search(r"annv\.?\s*dt", str(word.get("text") or ""), re.IGNORECASE):
                continue
            anchor_top = float(word.get("top", 0))
            anchor_x1 = float(word.get("x1", 0))
            right = [
                other
                for other in words
                if other is not word
                and abs(float(other.get("top", 0)) - anchor_top) <= 4
                and float(other.get("x0", 0)) >= anchor_x1 - 2
            ]
            right.sort(key=lambda other: float(other.get("x0", 0)))
            for other in right:
                label = _anniversary_year_label(str(other.get("text") or ""))
                if label:
                    return label
    return ""


def _metlife_mailing_address(text):
    """P.O. Box address after the insurance name on a Mail Claims to line.

    "Mail Claims to: MetLife Dental Claims, P.O. Box 981282, El Paso TX, 79998"
    becomes "P.O. Box 981282, El Paso TX, 79998".
    """
    compact = re.sub(r"\s+", " ", str(text or ""))
    match = re.search(r"mail\s+claims\s+to\s*:\s*(.{0,240})", compact, re.IGNORECASE)
    if not match:
        return ""
    po_box = re.search(r"P\.?\s*O\.?\s*Box\b[^|]{0,160}", match.group(1), re.IGNORECASE)
    if not po_box:
        return ""
    address = re.split(
        r"\s+(?=(?:Fax\s+to|Phone|Privacy)\b|\d{1,3}-\d{3})",
        po_box.group(0),
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    # End at the ZIP code. OCR can run the next column onto the same line
    # ("... El Paso TX, 79998 Customer service hours: ...").
    through_zip = re.match(r".*?\b[A-Z]{2},?\s+\d{5}(?:-\d{4})?\b", address)
    if through_zip:
        address = through_zip.group(0)
    return _clean_extracted(address)


def _metlife_help_phone(text):
    """Numeric phone in parentheses after Phone: in We're here to help.

    "Phone: 1-877-MET-DDS9 (1-877-638-3379)" becomes "1-877-638-3379".
    """
    compact = re.sub(r"\s+", " ", str(text or ""))
    help_at = re.search(r"we.re here to help", compact, re.IGNORECASE)
    if not help_at:
        return ""
    window = compact[help_at.end():help_at.end() + 600]
    match = re.search(
        r"Phone\s*:\s*[^()]{0,40}\(\s*([^)]+?)\s*\)",
        window,
        re.IGNORECASE,
    )
    if not match:
        return ""
    return _clean_extracted(match.group(1))


_OCR_MAX_PAGES = 3


def _ocr_image_only_pages_text(
    pdf_bytes, page_word_lists, max_pages=_OCR_MAX_PAGES, from_start=False, config=""
):
    """OCR text of pages that are only a picture (no text layer).

    Some MetLife printouts end with a screenshot of the "We're here to help"
    block, so "Mail Claims to" and the phone exist only as pixels. Pages with
    no words in page_word_lists are candidates; only the last few that hold an
    image are read (the first few when from_start is set). Returns "" when
    Tesseract is not installed or OCR fails, so uploads still work without it.
    """
    candidates = [i for i, words in enumerate(page_word_lists or []) if not words]
    if not candidates:
        return ""
    try:
        import pdfplumber
        import pytesseract
    except ImportError:
        return ""
    texts = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            image_pages = [
                pdf.pages[i]
                for i in candidates
                if i < len(pdf.pages) and pdf.pages[i].images
            ]
            chosen = image_pages[:max_pages] if from_start else image_pages[-max_pages:]
            for page in chosen:
                image = page.to_image(resolution=300).original
                texts.append(pytesseract.image_to_string(image, config=config) or "")
    except Exception:
        return "\n".join(texts)
    return "\n".join(texts)


_OCR_RESOLUTION = 300


def _ocr_without_table_lines(image, min_length=60):
    """Grayscale image with long horizontal / vertical dark runs (table
    borders) turned white. Bordered table cells OCR badly otherwise ("D0120
    | Oral Exam | 100%" comes out as noise). min_length is in pixels.
    """
    import numpy as np
    from PIL import Image

    gray = np.asarray(image.convert("L")).copy()
    dark = gray < 160
    for transpose in (False, True):
        cells = dark.T if transpose else dark
        rows, cols = cells.shape
        if cols < min_length:
            continue
        sums = np.cumsum(np.pad(cells.astype(np.int32), ((0, 0), (1, 0))), axis=1)
        # full[r, j]: pixels j .. j + min_length - 1 are all dark.
        full = (sums[:, min_length:] - sums[:, :-min_length]) == min_length
        # Spread each full window back over its pixels.
        marks = np.zeros((rows, cols + 1), dtype=np.int32)
        marks[:, : full.shape[1]] += full
        marks[:, min_length : min_length + full.shape[1]] -= full
        line = np.cumsum(marks, axis=1)[:, :cols] > 0
        if transpose:
            line = line.T
        gray[line] = 255
    return Image.fromarray(gray)


def _map_in_batches(function, items, workers):
    """function(item) for each item, in order, "workers" at a time. Items are
    taken one batch at a time, so only a few page images are in memory."""
    if workers <= 1:
        yield from map(function, items)
        return
    items = iter(items)
    with ThreadPoolExecutor(max_workers=workers) as pool:
        while True:
            batch = list(itertools.islice(items, workers))
            if not batch:
                return
            yield from pool.map(function, batch)


def _ocr_image_only_pages_words(
    pdf_bytes,
    page_word_lists,
    max_pages,
    config="",
    max_text_words=0,
    resolution=None,
    only_pages=None,
    preprocess=None,
    workers=1,
    check_content=True,
):
    """OCR of the first image-only pages as (text, {page_index: words}).

    Words use the pdfplumber shape (text, x0, x1, top, bottom) in PDF
    points, so layout readers work on screenshots too. The text is rebuilt
    from Tesseract's lines. Returns ("", {}) when Tesseract is missing or
    OCR fails. "workers" pages are read at the same time. check_content=False
    skips the (slow) check that a page has an image or curves.
    """
    # max_text_words lets a screenshot page with a few text-layer words (a
    # logo, a stamp, table-border dashes) still count as image-only. Words
    # without a letter or digit ("-") are not counted then.
    def text_word_count(words):
        if not max_text_words:
            return len(words or [])
        return sum(
            1 for word in words or [] if re.search(r"[A-Za-z0-9]", str(word.get("text", "")))
        )

    candidates = [
        i
        for i, words in enumerate(page_word_lists or [])
        if text_word_count(words) <= max_text_words
        and (only_pages is None or i in only_pages)
    ]
    if not candidates:
        return "", {}
    resolution = resolution or _OCR_RESOLUTION
    try:
        import pdfplumber
        import pytesseract
    except ImportError as error:
        logger.warning("OCR skipped: %s is not installed", error)
        return "", {}
    scale = 72.0 / resolution
    texts = []
    pages = {}
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            # With max_text_words, pages whose text is drawn as vector
            # outlines (curves, no image) are OCR'd too.
            chosen = [
                i
                for i in candidates
                if i < len(pdf.pages)
                and (
                    not check_content
                    or pdf.pages[i].images
                    or (max_text_words and pdf.pages[i].curves)
                )
            ][:max_pages]

            def page_images():
                for page_index in chosen:
                    image = pdf.pages[page_index].to_image(resolution=resolution).original
                    yield page_index, preprocess(image) if preprocess else image

            def read_page(item):
                page_index, image = item
                return page_index, pytesseract.image_to_data(
                    image, config=config, output_type=pytesseract.Output.DICT
                )

            for page_index, data in _map_in_batches(read_page, page_images(), workers):
                words = []
                lines = {}
                for n, raw in enumerate(data.get("text") or []):
                    token = str(raw or "").strip()
                    if not token:
                        continue
                    left = float(data["left"][n]) * scale
                    top = float(data["top"][n]) * scale
                    words.append(
                        {
                            "text": token,
                            "x0": left,
                            "x1": left + float(data["width"][n]) * scale,
                            "top": top,
                            "bottom": top + float(data["height"][n]) * scale,
                        }
                    )
                    line_key = (data["block_num"][n], data["par_num"][n], data["line_num"][n])
                    lines.setdefault(line_key, []).append(token)
                pages[page_index] = words
                texts.append("\n".join(" ".join(tokens) for tokens in lines.values()))
    except Exception:
        # Most often the tesseract program is missing on the server.
        logger.exception("OCR failed after %d page(s)", len(pages))
        return "\n".join(texts), pages
    return "\n".join(texts), pages


def _metlife_with_next_page(page_word_lists):
    """Each page plus the next page, shifted so tops stay in order.

    A printout often ends a section at the bottom of a page and continues it
    at the top of the next page. Readers that look below a header then see
    those wrapped lines.
    """
    pages = [list(words or []) for words in page_word_lists or []]
    extended = []
    for index, words in enumerate(pages):
        combined = [dict(word) for word in words]
        if words and index + 1 < len(pages):
            floor = max(float(word.get("top", 0)) for word in words) + 8
            for word in pages[index + 1]:
                copy = dict(word)
                copy["top"] = floor + float(word.get("top", 0))
                if copy.get("bottom") is not None:
                    copy["bottom"] = floor + float(copy.get("bottom") or 0)
                combined.append(copy)
        extended.append(combined)
    return extended


def _metlife_employer_group(page_word_lists):
    """Employer name and group number under Employer / Group #.

    The name is the text line. The number is the digits on the following line.
    """
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "employer" not in tokens or "group" not in tokens:
                continue
            employer = next(word for word in row if _word_token(word) == "employer")
            address = next(
                (word for word in row if _word_token(word) == "address"),
                None,
            )
            left = float(employer.get("x0", 0)) - 2
            right = (
                float(address.get("x0", 0)) - 6
                if address is not None and float(address.get("x0", 0)) > left + 20
                else left + 260
            )
            header_top = float(employer.get("top", 0))
            name_parts = []
            number = ""
            previous_top = header_top
            for top, text in _column_lines(words, left, right, header_top):
                if top - previous_top > 36:
                    break
                previous_top = top
                compact = re.sub(r"\s+", "", text)
                if re.fullmatch(r"[\d\-]+", compact):
                    if not number:
                        number = compact
                    # Network and subscriber lines sit under the same column
                    # on some printouts. The group number ends the block.
                    break
                name_parts.append(text)
            name = _clean_extracted(" ".join(name_parts))
            if name or number:
                return name, number
    return "", ""


def _metlife_group_name(page_word_lists):
    """Employer name under Employer / Group #."""
    return _metlife_employer_group(page_word_lists)[0]


def _metlife_provider_network_status(page_word_lists):
    """Selected value after Show Benefit Maximums & Deductibles for:."""
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if not {"show", "benefit", "maximums", "deductibles", "for"} <= tokens:
                continue
            anchor = next(word for word in row if _word_token(word) == "for")
            right = [
                word
                for word in row
                if float(word.get("x0", 0)) >= float(anchor.get("x1", 0)) - 1
            ]
            right.sort(key=lambda word: float(word.get("x0", 0)))
            text = " ".join(str(word.get("text") or "").strip() for word in right)
            cleaned = _clean_extracted(text)
            if cleaned:
                return cleaned
    return ""


def _metlife_amount_above(words, label, max_above=36):
    """Dollar amount on the line just above a total or remaining label."""
    label_top = float(label.get("top", 0))
    label_x0 = float(label.get("x0", 0))
    label_x1 = float(label.get("x1", 0))
    pieces = []
    for word in words or []:
        top = float(word.get("top", 0))
        if not (label_top - max_above <= top < label_top - 1):
            continue
        x0 = float(word.get("x0", 0))
        x1 = float(word.get("x1", 0))
        if x1 < label_x0 - 48 or x0 > label_x1 + 6:
            continue
        text = str(word.get("text") or "").strip()
        if text == "$" or re.fullmatch(r"[\d,]+(?:\.\d{2})?", text):
            pieces.append(word)
    if not pieces:
        return ""
    closest_top = max(float(word.get("top", 0)) for word in pieces)
    pieces = [
        word
        for word in pieces
        if abs(float(word.get("top", 0)) - closest_top) <= 3
    ]
    numbers = [
        word
        for word in pieces
        if re.fullmatch(r"[\d,]+(?:\.\d{2})?", str(word.get("text") or "").strip())
    ]
    overlapping = [
        word
        for word in numbers
        if float(word.get("x1", 0)) > label_x0 - 4
        and float(word.get("x0", 0)) < label_x1 + 6
    ]
    if overlapping:
        number_x0 = min(float(word.get("x0", 0)) for word in overlapping)
        pieces = [
            word
            for word in pieces
            if word in overlapping
            or (
                str(word.get("text") or "").strip() == "$"
                and number_x0 - 16 <= float(word.get("x0", 0)) <= number_x0 + 4
            )
        ]
    pieces.sort(key=lambda word: float(word.get("x0", 0)))
    amount = "".join(str(word.get("text") or "").strip() for word in pieces)
    if not amount.startswith("$"):
        # A narrow print wraps the dollar sign onto the line above the digits.
        number_x0 = min(float(word.get("x0", 0)) for word in pieces)
        number_x1 = max(float(word.get("x1", 0)) for word in pieces)
        for word in words or []:
            if str(word.get("text") or "").strip() != "$":
                continue
            top = float(word.get("top", 0))
            if not (closest_top - 22 <= top < closest_top - 1):
                continue
            if float(word.get("x1", 0)) < number_x0 - 8 or float(word.get("x0", 0)) > number_x0 + 8:
                continue
            amount = "$" + amount
            break
    if re.fullmatch(_MONEY_AMOUNT, amount):
        return amount
    return ""


def _metlife_annual_maximum_value(page_word_lists, label):
    """Annual amount in Benefit Maximums for a label such as total or remaining.

    The Lifetime column and the Deductibles section are not used.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        header_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "benefit" in tokens and "maximums" in tokens and "show" not in tokens:
                header_top = min(float(word.get("top", 0)) for word in row)
                break
        if header_top is None:
            continue
        end_top = None
        for row in rows:
            top = min(float(word.get("top", 0)) for word in row)
            if top <= header_top + 8:
                continue
            tokens = {_word_token(word) for word in row}
            if (
                "deductibles" in tokens
                and "maximums" not in tokens
                and "show" not in tokens
            ):
                end_top = top
                break
        if end_top is None:
            end_top = header_top + 400
        section = [
            word
            for word in words
            if header_top < float(word.get("top", 0)) < end_top
        ]
        annual = next(
            (word for word in section if _word_token(word) == "annual"),
            None,
        )
        if annual is None:
            continue
        lifetime = next(
            (word for word in section if _word_token(word) == "lifetime"),
            None,
        )
        right_limit = (
            float(lifetime.get("x0", 0)) - 4
            if lifetime is not None
            else float(annual.get("x0", 0)) + 700
        )
        left_limit = float(annual.get("x0", 0))
        labels = [
            word
            for word in section
            if _word_token(word) == label
            and left_limit < float(word.get("x0", 0)) < right_limit
        ]
        labels.sort(key=lambda word: float(word.get("top", 0)))
        for item in labels:
            amount = _metlife_amount_above(section, item)
            if amount:
                return amount
    return ""


def _metlife_annual_max_amount(page_word_lists):
    """Total for Annual in Benefit Maximums."""
    return _metlife_annual_maximum_value(page_word_lists, "total")


def _metlife_annual_max_remaining(page_word_lists):
    """Remaining for Annual in Benefit Maximums."""
    return _metlife_annual_maximum_value(page_word_lists, "remaining")


def _metlife_lifetime_maximum_value(page_word_lists, label):
    """Lifetime amount in Benefit Maximums for total or remaining.

    The Annual column and the Deductibles section are not used.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        header_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "benefit" in tokens and "maximums" in tokens and "show" not in tokens:
                header_top = min(float(word.get("top", 0)) for word in row)
                break
        if header_top is None:
            continue
        end_top = None
        for row in rows:
            top = min(float(word.get("top", 0)) for word in row)
            if top <= header_top + 8:
                continue
            tokens = {_word_token(word) for word in row}
            if (
                "deductibles" in tokens
                and "maximums" not in tokens
                and "show" not in tokens
            ):
                end_top = top
                break
        if end_top is None:
            end_top = header_top + 400
        section = [
            word
            for word in words
            if header_top < float(word.get("top", 0)) < end_top
        ]
        lifetime = next(
            (word for word in section if _word_token(word) == "lifetime"),
            None,
        )
        if lifetime is None:
            continue
        left_limit = float(lifetime.get("x0", 0))
        labels = [
            word
            for word in section
            if _word_token(word) == label and float(word.get("x0", 0)) > left_limit
        ]
        labels.sort(key=lambda word: float(word.get("top", 0)))
        for item in labels:
            amount = _metlife_amount_above(section, item)
            if amount:
                return amount
    return ""


def _metlife_ortho_lifetime_max(page_word_lists):
    """Total for Lifetime in Benefit Maximums."""
    return _metlife_lifetime_maximum_value(page_word_lists, "total")


def _metlife_ortho_ltm_remaining(page_word_lists):
    """Remaining for Lifetime in Benefit Maximums."""
    return _metlife_lifetime_maximum_value(page_word_lists, "remaining")


def _metlife_max_applies_to_preventative(page_word_lists):
    """Yes when the Annual text in Benefit Maximums contains Preventive."""
    skip_tokens = {"remaining", "total", "used", "paid", "to", "date"}
    # The Benefit Maximums heading can be the last line of a page, with the
    # "for Diagnostic, Preventive, ..." text at the top of the next page.
    for words in _metlife_with_next_page(page_word_lists):
        rows = _cluster_word_rows(words)
        header_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "benefit" in tokens and "maximums" in tokens and "show" not in tokens:
                header_top = min(float(word.get("top", 0)) for word in row)
                break
        if header_top is None:
            continue
        end_top = header_top + 400
        for row in rows:
            top = min(float(word.get("top", 0)) for word in row)
            if top <= header_top + 8:
                continue
            tokens = {_word_token(word) for word in row}
            if (
                "deductibles" in tokens
                and "maximums" not in tokens
                and "show" not in tokens
            ):
                end_top = top
                break
        section = [
            word
            for word in words
            if header_top < float(word.get("top", 0)) < end_top
        ]
        annual = next(
            (word for word in section if _word_token(word) == "annual"),
            None,
        )
        if annual is None:
            continue
        lifetime = next(
            (word for word in section if _word_token(word) == "lifetime"),
            None,
        )
        annual_top = float(annual.get("top", 0))
        annual_x = float(annual.get("x0", 0))
        lifetime_x = (
            float(lifetime.get("x0", 0)) if lifetime is not None else annual_x + 700
        )
        footnote_top = end_top
        for word in section:
            if str(word.get("text") or "").strip() != "*":
                continue
            top = float(word.get("top", 0))
            if annual_top < top < footnote_top:
                footnote_top = top
        amount_x = lifetime_x
        for word in section:
            top = float(word.get("top", 0))
            x0 = float(word.get("x0", 0))
            if not (annual_top < top < footnote_top):
                continue
            if not (annual_x - 4 <= x0 < lifetime_x):
                continue
            text = str(word.get("text") or "").strip()
            if (
                text == "$"
                or _word_token(word) in skip_tokens
                or re.fullmatch(r"[\d,]+(?:\.\d{2})?", text)
            ):
                if x0 < amount_x:
                    amount_x = x0
        chosen = []
        for word in section:
            top = float(word.get("top", 0))
            x0 = float(word.get("x0", 0))
            if not (annual_top < top < footnote_top):
                continue
            if not (annual_x - 4 <= x0 < amount_x - 4):
                continue
            text = str(word.get("text") or "").strip()
            if not text or text == "$":
                continue
            if _word_token(word) in skip_tokens:
                continue
            if re.fullmatch(r"[\d,]+(?:\.\d{2})?", text):
                continue
            chosen.append(word)
        prose = _clean_extracted(
            " ".join(str(word.get("text") or "").strip() for word in chosen)
        )
        if not prose:
            continue
        if re.search(r"preventive", prose, re.IGNORECASE):
            return "Yes"
        return "No"
    return ""


_METLIFE_PERCENT_RE = re.compile(r"\d{1,3}%(?:-\d{1,3}%)?")


def _metlife_covered_header(words):
    """Covered Services header band and the In-Network column anchor.

    Some printouts keep "In-Network" on one line. Others wrap it as "In-"
    above "Network".
    """
    rows = _cluster_word_rows(words)
    for index, row in enumerate(rows):
        tokens = {_word_token(word) for word in row}
        if "procedure" not in tokens or "category" not in tokens:
            continue
        row_top = min(float(word.get("top", 0)) for word in row)
        band = []
        for other in rows[max(0, index - 2) : index + 3]:
            other_top = min(float(word.get("top", 0)) for word in other)
            if abs(other_top - row_top) <= 28:
                band.extend(other)
        band_tokens = {_word_token(word) for word in band}
        if "in-network" in band_tokens:
            anchor = next(word for word in band if _word_token(word) == "in-network")
        elif "in-" in band_tokens and "network" in band_tokens:
            networks = [word for word in band if _word_token(word) == "network"]
            anchor = min(networks, key=lambda word: float(word.get("x0", 0)))
        else:
            continue
        return band, anchor
    return None, None


METLIFE_NETWORK_IN = "in"
METLIFE_NETWORK_OUT = "out"


# Covered Services can be collapsed in the printout. The ADA code table then
# holds the only Benefit Level, already for the selected network.
METLIFE_CATEGORY_FALLBACK_CODES = {
    "preventative": "D1110",
    "basic": "D2140",
    "major": "D5110",
    "endo": "D3310",
    "perio": "D4341",
    "oral_surgery": "D7140",
}


def _metlife_network(page_word_lists):
    """Out when Provider Network Status says Out-of-Network, else In."""
    status = _metlife_provider_network_status(page_word_lists).lower()
    if re.search(r"\bout\b|out-of", status):
        return METLIFE_NETWORK_OUT
    return METLIFE_NETWORK_IN


def _metlife_benefit_column_bounds(header, anchor):
    """Left and right x of the Benefit Level column headed by anchor."""
    anchor_x = float(anchor.get("x0", 0))
    benefits = [word for word in header if _word_token(word) == "benefit"]
    left_benefits = [word for word in benefits if float(word.get("x0", 0)) <= anchor_x]
    right_benefits = [word for word in benefits if float(word.get("x0", 0)) > anchor_x]
    if not left_benefits:
        return None
    left = float(max(left_benefits, key=lambda word: float(word.get("x0", 0))).get("x0", 0)) - 4
    right = (
        float(min(right_benefits, key=lambda word: float(word.get("x0", 0))).get("x0", 0)) - 6
        if right_benefits
        else anchor_x + 220
    )
    return left, right


def _metlife_out_of_network_anchor(header, in_network):
    """Out-of-Network header word, also when wrapped as "Out-of-" over "Network"."""
    in_x = float(in_network.get("x0", 0))
    for word in header:
        if _word_token(word) == "out-of-network":
            return word
    tokens = {_word_token(word) for word in header}
    if "out-of-" not in tokens:
        return None
    networks = [
        word
        for word in header
        if _word_token(word) == "network" and float(word.get("x0", 0)) > in_x + 20
    ]
    if not networks:
        return None
    return min(networks, key=lambda word: float(word.get("x0", 0)))


def _metlife_covered_columns(words, network=METLIFE_NETWORK_IN):
    """Header top, label right edge, and value column bounds for Covered Services.

    Category names always sit left of the In-Network column. Values come from
    Benefit Level, In-Network or Benefit Level, Out-of-Network.
    """
    header, in_network = _metlife_covered_header(words)
    if header is None or in_network is None:
        return None
    in_bounds = _metlife_benefit_column_bounds(header, in_network)
    if in_bounds is None:
        return None
    anchor = in_network
    bounds = in_bounds
    if network == METLIFE_NETWORK_OUT:
        anchor = _metlife_out_of_network_anchor(header, in_network)
        if anchor is None:
            return None
        bounds = _metlife_benefit_column_bounds(header, anchor)
        if bounds is None:
            return None
    header_top = float(in_network.get("top", 0))
    return header_top, in_bounds[0], bounds[0], bounds[1]


def _metlife_covered_service_percent(
    page_word_lists, category, network=METLIFE_NETWORK_IN
):
    """Benefit Level percentage for one Covered Services category.

    In-Network or Out-of-Network column, picked by network.
    """
    target = str(category or "").strip().lower()
    if not target:
        return ""
    for words in page_word_lists or []:
        columns = _metlife_covered_columns(words, network)
        if columns is None:
            continue
        header_top, label_right, left, right = columns

        def _label_on_row(row):
            label_words = [
                word for word in row if float(word.get("x0", 0)) < label_right
            ]
            label_words.sort(key=lambda word: float(word.get("x0", 0)))
            return _clean_extracted(
                " ".join(str(word.get("text") or "").strip() for word in label_words)
            ).lower()

        rows = [
            row
            for row in _cluster_word_rows(words)
            if min(float(word.get("top", 0)) for word in row) > header_top + 2
        ]
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            label = _label_on_row(row)
            if not label:
                continue
            # A narrow print wraps "(Removable)" or "MAXILLOFACIAL SURGERY"
            # onto the next line of the category name.
            if label != target:
                prev_top = row_top
                for nxt in rows[index + 1 : index + 4]:
                    nxt_top = min(float(word.get("top", 0)) for word in nxt)
                    if nxt_top - prev_top > 26:
                        break
                    nxt_label = _label_on_row(nxt)
                    # Deductible text sits between the wrapped parts of the name.
                    if not nxt_label:
                        continue
                    label = _clean_extracted(label + " " + nxt_label).lower()
                    prev_top = nxt_top
                    if label == target:
                        break
            if label != target:
                continue
            chosen = []
            for other in words:
                text = str(other.get("text") or "").strip()
                if not _METLIFE_PERCENT_RE.fullmatch(text):
                    continue
                if not (left <= float(other.get("x0", 0)) < right):
                    continue
                if abs(float(other.get("top", 0)) - row_top) > 56:
                    continue
                chosen.append(other)
            if not chosen:
                continue
            chosen.sort(key=lambda other: abs(float(other.get("top", 0)) - row_top))
            return _display_coverage(str(chosen[0].get("text") or "").strip())
    return ""


def _metlife_preventative(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for PREVENTIVE."""
    return _metlife_covered_service_percent(page_word_lists, "preventive", network)


def _metlife_basic(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for RESTORATIVE."""
    return _metlife_covered_service_percent(page_word_lists, "restorative", network)


def _metlife_major(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for PROSTHODONTICS (Removable)."""
    return _metlife_covered_service_percent(page_word_lists, "prosthodontics (removable)", network)


def _metlife_endo(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for ENDODONTICS."""
    return _metlife_covered_service_percent(page_word_lists, "endodontics", network)


def _metlife_perio(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for PERIODONTICS."""
    return _metlife_covered_service_percent(page_word_lists, "periodontics", network)


def _metlife_oral_surgery(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for ORAL AND MAXILLOFACIAL SURGERY."""
    return _metlife_covered_service_percent(page_word_lists, "oral and maxillofacial surgery", network)


def _metlife_orthodontics(page_word_lists, network=METLIFE_NETWORK_IN):
    """In-Network or Out-of-Network Benefit Level for ORTHODONTICS."""
    return _metlife_covered_service_percent(page_word_lists, "orthodontics", network)


def _metlife_ada_ortho_row(text):
    """(Benefit Level, Deductible) of the D8080 row in the ADA code search:

        D8080 No Limitations 0-26 NO 50% 50%

    gives ("50%", "No"); some prints have a fee before the percentage. ("", "") when the row is missing or not covered.
    Used when a print has no Covered Services table, or a page break splits
    its Orthodontics row.
    """
    row = re.search(
        r"^D8080\b.*?\b(YES|NO)\s+(?:\$[\d,.]+\s+)?(\d{1,3}%)",
        str(text or ""),
        re.IGNORECASE | re.MULTILINE,
    )
    return (row.group(2), row.group(1).capitalize()) if row else ("", "")


def _metlife_ortho_deductible(page_word_lists, network=METLIFE_NETWORK_IN):
    """Deductible Applies value for the Orthodontics category.

    In-Network or Out-of-Network column, picked by network. Other categories
    are not used.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        columns = _metlife_covered_columns(words, network)
        if columns is None:
            continue
        header_top, label_right, left, right = columns
        category_top = None
        for row in _cluster_word_rows(words):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= header_top + 2:
                continue
            label_words = [word for word in row if float(word.get("x0", 0)) < label_right]
            label_words.sort(key=lambda word: float(word.get("x0", 0)))
            label = _clean_extracted(
                " ".join(str(word.get("text") or "").strip() for word in label_words)
            ).lower()
            if label != "orthodontics":
                continue
            category_top = row_top
            break
        if category_top is None:
            continue
        for row in _cluster_word_rows(words):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= category_top or row_top - category_top > 90:
                continue
            column = [
                word
                for word in row
                if left <= float(word.get("x0", 0)) < right
            ]
            column.sort(key=lambda word: float(word.get("x0", 0)))
            tokens = [_word_token(word) for word in column]
            if "deductible" not in tokens or "applies" not in tokens:
                continue
            if "not" in tokens:
                continue
            start = tokens.index("applies") + 1
            value_words = [
                word
                for word in column[start:]
                if _word_token(word) not in {"", ":"}
            ]
            text = _clean_extracted(
                " ".join(str(word.get("text") or "") for word in value_words)
            )
            if text:
                return text
    return ""


def _metlife_ada_table_top(words):
    """Top of a stacked Procedure / Code header.

    Later pages of a printout repeat that header and omit "Search procedures
    by ADA codes".
    """
    for word in words or []:
        if _word_token(word) != "code":
            continue
        word_x = float(word.get("x0", 0))
        word_top = float(word.get("top", 0))
        for other in words:
            if _word_token(other) != "procedure":
                continue
            if abs(float(other.get("x0", 0)) - word_x) > 20:
                continue
            gap = word_top - float(other.get("top", 0))
            if 0 < gap <= 40:
                return float(other.get("top", 0)) - 1
    return None


def _metlife_ada_benefit_level(page_word_lists, code):
    """Benefit Level for one Procedure Code in Search procedures by ADA codes.

    Patient Responsibility is the next column and is not used.
    """
    target = str(code or "").strip().lower().rstrip("*")
    if not target:
        return ""
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        search_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if {"search", "procedures", "ada"} <= tokens:
                search_top = min(float(word.get("top", 0)) for word in row)
                break
        # Results pages repeat the column header without the search title.
        if search_top is None:
            search_top = _metlife_ada_table_top(words)
            if search_top is None:
                continue
        code_header = None
        level_header = None
        for row in rows:
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= search_top:
                continue
            for word in row:
                token = _word_token(word)
                word_x = float(word.get("x0", 0))
                word_top = float(word.get("top", 0))
                if token == "code" and code_header is None:
                    for other in words:
                        if _word_token(other) != "procedure":
                            continue
                        if abs(float(other.get("x0", 0)) - word_x) > 20:
                            continue
                        if not (0 < word_top - float(other.get("top", 0)) <= 40):
                            continue
                        code_header = word
                        break
                if token == "level" and level_header is None:
                    for other in words:
                        if _word_token(other) != "benefit":
                            continue
                        if abs(float(other.get("x0", 0)) - word_x) > 20:
                            continue
                        if not (0 < word_top - float(other.get("top", 0)) <= 40):
                            continue
                        level_header = word
                        break
        if code_header is None or level_header is None:
            continue
        level_x = float(level_header.get("x0", 0))
        level_top = float(level_header.get("top", 0))
        right_edge = None
        for word in words:
            if float(word.get("x0", 0)) <= level_x + 20:
                continue
            top = float(word.get("top", 0))
            if not (level_top - 40 <= top <= level_top + 4):
                continue
            if _word_token(word) not in {"patient", "responsibility"}:
                continue
            x0 = float(word.get("x0", 0))
            if right_edge is None or x0 < right_edge:
                right_edge = x0
        left = level_x - 8
        right = right_edge - 6 if right_edge is not None else level_x + 160
        code_x = float(code_header.get("x0", 0))
        code_top = float(code_header.get("top", 0))
        for word in words:
            if _word_token(word).rstrip("*") != target:
                continue
            if abs(float(word.get("x0", 0)) - code_x) > 40:
                continue
            row_top = float(word.get("top", 0))
            if row_top <= code_top:
                continue
            chosen = []
            for other in words:
                text = str(other.get("text") or "").strip()
                if not _METLIFE_PERCENT_RE.fullmatch(text):
                    continue
                if not (left <= float(other.get("x0", 0)) < right):
                    continue
                if abs(float(other.get("top", 0)) - row_top) > 12:
                    continue
                chosen.append(other)
            if not chosen:
                continue
            chosen.sort(key=lambda other: abs(float(other.get("top", 0)) - row_top))
            return _display_coverage(str(chosen[0].get("text") or "").strip())
    return ""


def _metlife_periodic_exams(page_word_lists):
    """Benefit Level for procedure code D0120 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D0120")


def _metlife_ada_frequency_limit(page_word_lists, code):
    """Frequency Limit for one Procedure Code in Search procedures by ADA codes.

    Wrapped lines above and below the code belong to that procedure. Age Limit
    is the next column and is not used.
    """
    target = str(code or "").strip().lower().rstrip("*")
    if not target:
        return ""
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        search_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if {"search", "procedures", "ada"} <= tokens:
                search_top = min(float(word.get("top", 0)) for word in row)
                break
        # Results pages repeat the column header without the search title.
        if search_top is None:
            search_top = _metlife_ada_table_top(words)
            if search_top is None:
                continue
        code_header = None
        frequency = None
        for row in rows:
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= search_top:
                continue
            for word in row:
                token = _word_token(word)
                word_x = float(word.get("x0", 0))
                word_top = float(word.get("top", 0))
                if token == "code" and code_header is None:
                    for other in words:
                        if _word_token(other) != "procedure":
                            continue
                        if abs(float(other.get("x0", 0)) - word_x) > 20:
                            continue
                        if not (0 < word_top - float(other.get("top", 0)) <= 40):
                            continue
                        code_header = word
                        break
                if token == "frequency" and frequency is None:
                    frequency = word
        if code_header is None or frequency is None:
            continue
        freq_x = float(frequency.get("x0", 0))
        freq_top = float(frequency.get("top", 0))
        limit = None
        for word in words:
            if abs(float(word.get("top", 0)) - freq_top) > 3:
                continue
            if _word_token(word) != "limit":
                continue
            if float(word.get("x0", 0)) <= freq_x:
                continue
            if limit is None or float(word.get("x0", 0)) < float(limit.get("x0", 0)):
                limit = word
        if limit is None:
            # A narrow print stacks Limit under Frequency instead of beside it.
            for word in words:
                if _word_token(word) != "limit":
                    continue
                if abs(float(word.get("x0", 0)) - freq_x) > 20:
                    continue
                gap = float(word.get("top", 0)) - freq_top
                # 12pt in narrow prints; 24pt when a Network Fee column
                # makes the header three lines tall.
                if not (0 < gap <= 30):
                    continue
                limit = word
                break
        if limit is None:
            continue
        left = freq_x - 4
        right_edge = None
        for word in words:
            x0 = float(word.get("x0", 0))
            if x0 <= float(limit.get("x1", 0)) + 2:
                continue
            if abs(float(word.get("top", 0)) - freq_top) > 24:
                continue
            if right_edge is None or x0 < right_edge:
                right_edge = x0
        right = right_edge - 4 if right_edge is not None else left + 180
        code_x = float(code_header.get("x0", 0))
        code_top = float(code_header.get("top", 0))
        procedures = []
        for word in words:
            token = _word_token(word)
            if not re.fullmatch(r"d\d{4}\*?", token):
                continue
            if abs(float(word.get("x0", 0)) - code_x) > 40:
                continue
            if float(word.get("top", 0)) <= code_top:
                continue
            procedures.append(word)
        procedures.sort(key=lambda word: float(word.get("top", 0)))
        for index, word in enumerate(procedures):
            if _word_token(word).rstrip("*") != target:
                continue
            this_top = float(word.get("top", 0))
            prev_top = (
                float(procedures[index - 1].get("top", 0)) if index else code_top
            )
            next_top = (
                float(procedures[index + 1].get("top", 0))
                if index + 1 < len(procedures)
                else this_top + 80
            )
            top_lo = (prev_top + this_top) / 2
            top_hi = (this_top + next_top) / 2
            chosen = [
                other
                for other in words
                if top_lo < float(other.get("top", 0)) < top_hi
                and left <= float(other.get("x0", 0)) < right
            ]
            chosen.sort(
                key=lambda other: (
                    float(other.get("top", 0)),
                    float(other.get("x0", 0)),
                )
            )
            text = _limitation_text_for_form(
                " ".join(str(other.get("text") or "").strip() for other in chosen)
            )
            if text:
                return text
    return ""


def _metlife_periodic_exams_limitations(page_word_lists):
    """Frequency Limit for procedure code D0120 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D0120")


def _metlife_limited_exams(page_word_lists):
    """Benefit Level for procedure code D0140 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D0140")


def _metlife_limited_exams_limitations(page_word_lists):
    """Frequency Limit for procedure code D0140 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D0140")


def _metlife_ada_last_date_of_service(page_word_lists, code):
    """Printed procedure code and Last Date of Service for one ADA code.

    The Deductible column to the right is not used.
    """
    target = str(code or "").strip().lower().rstrip("*")
    if not target:
        return "", ""
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        search_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if {"search", "procedures", "ada"} <= tokens:
                search_top = min(float(word.get("top", 0)) for word in row)
                break
        # Results pages repeat the column header without the search title.
        if search_top is None:
            search_top = _metlife_ada_table_top(words)
            if search_top is None:
                continue
        code_header = None
        service_header = None
        service_last = None
        for row in rows:
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= search_top:
                continue
            for word in row:
                token = _word_token(word)
                word_x = float(word.get("x0", 0))
                word_top = float(word.get("top", 0))
                if token == "code" and code_header is None:
                    for other in words:
                        if _word_token(other) != "procedure":
                            continue
                        if abs(float(other.get("x0", 0)) - word_x) > 20:
                            continue
                        if not (0 < word_top - float(other.get("top", 0)) <= 40):
                            continue
                        code_header = word
                        break
                if token == "service" and service_header is None:
                    for other in words:
                        if _word_token(other) != "last":
                            continue
                        # "Service" sits a little to the right of "Last" on some prints.
                        if abs(float(other.get("x0", 0)) - word_x) > 40:
                            continue
                        if not (0 < word_top - float(other.get("top", 0)) <= 56):
                            continue
                        service_header = word
                        service_last = other
                        break
        if code_header is None or service_header is None:
            continue
        service_x = float(service_header.get("x0", 0))
        if service_last is not None:
            service_x = min(service_x, float(service_last.get("x0", 0)))
        service_top = float(service_header.get("top", 0))
        right_edge = None
        for word in words:
            x0 = float(word.get("x0", 0))
            if x0 <= float(service_header.get("x1", 0)) + 2:
                continue
            if abs(float(word.get("top", 0)) - service_top) > 24:
                continue
            if right_edge is None or x0 < right_edge:
                right_edge = x0
        left = service_x - 4
        right = right_edge - 4 if right_edge is not None else left + 120
        code_x = float(code_header.get("x0", 0))
        code_top = float(code_header.get("top", 0))
        procedures = []
        for word in words:
            token = _word_token(word)
            if not re.fullmatch(r"d\d{4}\*?", token):
                continue
            if abs(float(word.get("x0", 0)) - code_x) > 40:
                continue
            if float(word.get("top", 0)) <= code_top:
                continue
            procedures.append(word)
        procedures.sort(key=lambda word: float(word.get("top", 0)))
        for index, word in enumerate(procedures):
            if _word_token(word).rstrip("*") != target:
                continue
            this_top = float(word.get("top", 0))
            prev_top = (
                float(procedures[index - 1].get("top", 0)) if index else code_top
            )
            next_top = (
                float(procedures[index + 1].get("top", 0))
                if index + 1 < len(procedures)
                else this_top + 80
            )
            top_lo = (prev_top + this_top) / 2
            top_hi = (this_top + next_top) / 2
            chosen = [
                other
                for other in words
                if top_lo < float(other.get("top", 0)) < top_hi
                and left <= float(other.get("x0", 0)) < right
            ]
            chosen.sort(
                key=lambda other: (
                    float(other.get("top", 0)),
                    float(other.get("x0", 0)),
                )
            )
            dated = [
                other
                for other in chosen
                if str(other.get("text") or "").strip() == "-"
                or re.fullmatch(
                    r"\d{1,2}/\d{1,2}/\d{2,4}",
                    str(other.get("text") or "").strip(),
                )
            ]
            if dated:
                chosen = dated
            raw = re.sub(
                r"\s+",
                " ",
                " ".join(str(other.get("text") or "").strip() for other in chosen),
            ).strip()
            if raw == "-":
                text = "-"
            else:
                text = _clean_extracted(raw)
            printed = str(word.get("text") or "").strip()
            if text and printed:
                return printed, text
    return "", ""


def _metlife_last_dos_history(page_word_lists, codes, empty_label):
    """Last Date of Service for the given ADA codes.

    One shared date is "Last DOS <date>". A dash uses empty_label. Different
    dates keep the procedure code with each date.
    """
    found = []
    for code in codes:
        printed, value = _metlife_ada_last_date_of_service(page_word_lists, code)
        if not printed or not str(value or "").strip():
            continue
        if str(value).strip() == "-":
            text = empty_label
        else:
            text = _clean_extracted(value)
            if not text:
                continue
        found.append((printed, text))
    if len(found) != len(tuple(codes)):
        return ""
    values = [value for _printed, value in found]
    if len(set(values)) == 1:
        only = values[0]
        if only == empty_label:
            return empty_label
        return "Last DOS " + only
    return ", ".join("Last DOS %s %s" % (printed, value) for printed, value in found)


def _metlife_exam_history(page_word_lists):
    """Exam history from D0120, D0140, and D0150 Last Date of Service."""
    return _metlife_last_dos_history(
        page_word_lists, ("D0120", "D0140", "D0150"), "No History"
    )


def _metlife_prophy_history(page_word_lists):
    """Prophy history from D1110 and D1120 Last Date of Service."""
    return _metlife_last_dos_history(
        page_word_lists, ("D1110", "D1120"), "No History"
    )


def _metlife_bitewings_history(page_word_lists):
    """Bitewing history from D0274 and D0272 Last Date of Service."""
    return _metlife_last_dos_history(
        page_word_lists, ("D0274", "D0272"), "No History"
    )


def _metlife_fluoride_history(page_word_lists):
    """Fluoride history from D1206 and D1208 Last Date of Service."""
    return _metlife_last_dos_history(
        page_word_lists, ("D1206", "D1208"), "No History"
    )


def _metlife_pano_fmx_history(page_word_lists):
    """Pano/FMX history from D0210 and D0330 Last Date of Service."""
    return _metlife_last_dos_history(
        page_word_lists, ("D0210", "D0330"), "No History"
    )


def _metlife_fmx_pano_limitations(page_word_lists):
    """Frequency Limit for procedure code D0210 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D0210")


def _metlife_fmx_pano_frequency(page_word_lists):
    """Benefit Level for procedure code D0210 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D0210")


def _metlife_fmx_pano_shared_freq(page_word_lists):
    """Yes when D0210 and D0330 have the same Frequency Limit, otherwise No."""
    d0210 = _metlife_ada_frequency_limit(page_word_lists, "D0210")
    d0330 = _metlife_ada_frequency_limit(page_word_lists, "D0330")
    if not d0210 or not d0330:
        return ""
    left = re.sub(r"\s+", " ", d0210).strip().casefold()
    right = re.sub(r"\s+", " ", d0330).strip().casefold()
    return "Yes" if left == right else "No"


def _metlife_pas_d0220(page_word_lists):
    """Benefit Level for procedure code D0220 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D0220")


def _metlife_pas_d0220_limitations(page_word_lists):
    """Frequency Limit for procedure code D0220 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D0220")


def _metlife_bitewings_limitations(page_word_lists):
    """Frequency Limit for procedure code D0274 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D0274")


def _metlife_bitewings(page_word_lists):
    """Benefit Level for procedure code D0274 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D0274")


def _metlife_prophy(page_word_lists):
    """Benefit Level for procedure code D1110 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D1110")


def _metlife_prophy_limitations(page_word_lists):
    """Frequency Limit for procedure code D1110 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D1110")


def _metlife_fluoride_limitations(page_word_lists):
    """Frequency Limit for procedure code D1206 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D1206")


def _metlife_fluoride(page_word_lists):
    """Benefit Level for procedure code D1206 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D1206")


def _metlife_sealants(page_word_lists):
    """Benefit Level for procedure code D1351 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D1351")


def _metlife_posterior_composite(page_word_lists):
    """Benefit Level for procedure code D2391 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D2391")


def _metlife_posterior_composite_limitations(page_word_lists):
    """Frequency Limit for procedure code D2391 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D2391")


def _metlife_endo_d3310(page_word_lists):
    """Benefit Level for procedure code D3310 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D3310")


def _metlife_endo_d3310_limitations(page_word_lists):
    """Frequency Limit for procedure code D3310 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D3310")


def _metlife_simple_extraction(page_word_lists):
    """Benefit Level for procedure code D7140 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D7140")


def _metlife_simple_extraction_limitations(page_word_lists):
    """Frequency Limit for procedure code D7140 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D7140")


def _metlife_surgical_extraction(page_word_lists):
    """Benefit Level for procedure code D7210 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D7210")


def _metlife_bone_graft(page_word_lists):
    """Benefit Level for procedure code D7953 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D7953")


def _metlife_bone_graft_limitations(page_word_lists):
    """Frequency Limit for procedure code D7953 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D7953")


def _metlife_perio_maint(page_word_lists):
    """Benefit Level for procedure code D4910 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D4910")


def _metlife_perio_maint_limitations(page_word_lists):
    """Frequency Limit for procedure code D4910 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D4910")


def _metlife_srp(page_word_lists):
    """Benefit Level for procedure code D4341 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D4341")


def _metlife_srp_limitations(page_word_lists):
    """Frequency Limit for procedure code D4341 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D4341")


def _metlife_arestin(page_word_lists):
    """Benefit Level for procedure code D4381 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D4381")


def _metlife_fmd(page_word_lists):
    """Benefit Level for procedure code D4355 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D4355")


def _metlife_crown(page_word_lists):
    """Benefit Level for procedure code D2740 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D2740")


def _metlife_crown_limitations(page_word_lists):
    """Frequency Limit for procedure code D2740 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D2740")


def _metlife_buildup(page_word_lists):
    """Benefit Level for procedure code D2950 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D2950")


def _metlife_denture(page_word_lists):
    """Benefit Level for procedure code D5110 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D5110")


def _metlife_denture_limitations(page_word_lists):
    """Frequency Limit for procedure code D5110 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D5110")


def _metlife_implant(page_word_lists):
    """Benefit Level for procedure code D6010 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D6010")


def _metlife_abutment(page_word_lists):
    """Benefit Level for procedure code D6057 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D6057")


def _metlife_abutment_limitations(page_word_lists):
    """Frequency Limit for procedure code D6057 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D6057")


def _metlife_implant_crown(page_word_lists):
    """Benefit Level for procedure code D6058 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D6058")


def _metlife_palliative(page_word_lists):
    """Benefit Level for procedure code D9110 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D9110")


def _metlife_palliative_limitations(page_word_lists):
    """Frequency Limit for procedure code D9110 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D9110")


def _metlife_sedation(page_word_lists):
    """Benefit Level for procedure code D9223 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D9223")


def _metlife_nitrous(page_word_lists):
    """Benefit Level for procedure code D9230 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D9230")


def _metlife_nitrous_limitations(page_word_lists):
    """Frequency Limit for procedure code D9230 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D9230")


def _metlife_nightguard(page_word_lists):
    """Benefit Level for procedure code D9944 in the ADA code search table."""
    return _metlife_ada_benefit_level(page_word_lists, "D9944")


def _metlife_nightguard_limitations(page_word_lists):
    """Frequency Limit for procedure code D9944 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D9944")


def _metlife_sedation_limitations(page_word_lists):
    """Frequency Limit for procedure code D9223 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D9223")


def _metlife_implant_crown_limitations(page_word_lists):
    """Frequency Limit for procedure code D6058 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D6058")


def _metlife_implant_limitations(page_word_lists):
    """Frequency Limit for procedure code D6010 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D6010")


def _metlife_buildup_limitations(page_word_lists):
    """Frequency Limit for procedure code D2950 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D2950")


def _metlife_fmd_limitations(page_word_lists):
    """Frequency Limit for procedure code D4355 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D4355")


def _metlife_quads_allowed_one_day(page_word_lists):
    """Frequency Limit under PERIODONTAL SCALING/ ROOT PLANING.

    Planing may sit on the next line. The limit is the text after Frequency
    Limit and stops before Deductible. The next In-Network section is not used.
    Only the part after the first comma or slash is kept. A limit with neither
    becomes "No Restriction". Without that section, the D4341 Frequency Limit
    from the ADA code table is used the same way.
    """
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        for index, row in enumerate(rows):
            tokens = {_word_token(word) for word in row}
            if "periodontal" not in tokens or "root" not in tokens:
                continue
            if not any(token.startswith("scaling") for token in tokens):
                continue
            neighbor = tokens
            if index + 1 < len(rows):
                neighbor = tokens | {_word_token(word) for word in rows[index + 1]}
            if not any(token.startswith("planing") for token in neighbor):
                continue
            for later in rows[index + 1 :]:
                later_tokens = {_word_token(word).rstrip(":") for word in later}
                if "in-network" in later_tokens:
                    break
                if "frequency" not in later_tokens or "limit" not in later_tokens:
                    continue
                limit = min(
                    (
                        word
                        for word in later
                        if _word_token(word).rstrip(":") == "limit"
                    ),
                    key=lambda word: float(word.get("x0", 0)),
                )
                value_left = float(limit.get("x1", 0)) + 2
                value_words = [
                    word
                    for word in later
                    if float(word.get("x0", 0)) >= value_left
                ]
                value_words.sort(key=lambda word: float(word.get("x0", 0)))
                kept = []
                for word in value_words:
                    if _word_token(word) == "deductible":
                        break
                    kept.append(word)
                text = _clean_extracted(
                    " ".join(str(word.get("text") or "") for word in kept)
                )
                if text:
                    return _metlife_quads_after_separator(text)
    # Prints without the coverage detail block only list SRP as D4341 in the
    # ADA code table.
    text = _metlife_ada_frequency_limit(page_word_lists, "D4341")
    if text:
        return _metlife_quads_after_separator(text)
    return ""


def _metlife_quads_after_separator(text):
    """Text after the first comma or slash, else "No Restriction"."""
    match = re.search(r"[,/]", text)
    if not match:
        return "No Restriction"
    return _clean_extracted(text[match.end() :]) or "No Restriction"


def _metlife_arestin_limitations(page_word_lists):
    """Frequency Limit for procedure code D4381 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D4381")


def _metlife_surgical_extraction_limitations(page_word_lists):
    """Frequency Limit for procedure code D7210 in the ADA code search table."""
    return _metlife_ada_frequency_limit(page_word_lists, "D7210")


_METLIFE_DETAIL_STOP_RE = re.compile(
    r"^\s*(Age\s+Limit|Show\s+Procedures|https?://|\d{1,2}/\d{1,2}/\d{2,4},)",
    re.IGNORECASE,
)
_METLIFE_DETAIL_NOISE_RE = re.compile(
    r"\b(?:Deductible\s+(?:YES|NO)|MetLife\s+pays\s+\d+%|Patient\s+pays\s+\d+%"
    r"|IN-NETWORK|OUT-OF-NETWORK)\b",
    re.IGNORECASE,
)
_METLIFE_FREQUENCY_PERIOD_RE = re.compile(
    r"^\s*((?:\d+\s+TIMES?|ONCE|TWICE)\s+(?:IN|PER|EVERY)\s+"
    r"(?:\d+\s+)?(?:[A-Z]+\s+)?(?:LIFETIME|YEARS?|MONTHS?|DAYS?))\b\s*,?\s*(.*)$",
    re.IGNORECASE,
)


def _metlife_detail_frequency_limit(text, description_re):
    """Frequency Limit from a procedure detail block in the PDF text.

    Each block starts with the description ("SEALANTS") and has a
    "Frequency Limit:" line that may wrap. Wide prints put the network
    columns ("Deductible NO Deductible NO") between the wrapped lines; those
    are dropped.
    """
    lines = str(text or "").splitlines()
    for index, line in enumerate(lines):
        if not re.match(description_re, line.strip(), re.IGNORECASE):
            continue
        for j in range(index + 1, min(index + 8, len(lines))):
            if _METLIFE_DETAIL_STOP_RE.match(lines[j]):
                break
            match = re.search(r"Frequency\s+Limit\s*:\s*(.*)$", lines[j], re.IGNORECASE)
            if not match:
                continue
            parts = [_METLIFE_DETAIL_NOISE_RE.sub(" ", match.group(1))]
            for nxt in lines[j + 1 : j + 6]:
                if _METLIFE_DETAIL_STOP_RE.match(nxt):
                    break
                cleaned = _METLIFE_DETAIL_NOISE_RE.sub(" ", nxt).strip()
                if cleaned:
                    parts.append(cleaned)
            value = _clean_extracted(" ".join(parts))
            if value:
                return value
    return ""


def _metlife_d1351_frequency_parts(page_word_lists, text=""):
    """(period, rest) of the D1351 Frequency Limit.

    "1 TIME IN 60 MONTHS, PERMANENT MOLARS ONLY, EXCLUDING WISDOM TEETH"
    becomes ("1 TIME IN 60 MONTHS", "PERMANENT MOLARS ONLY, EXCLUDING
    WISDOM TEETH"). The detail block text is preferred because the ADA table
    cell can wrap and lose words. Returns ("", "") when the period is not found.
    """
    for full in (
        _metlife_detail_frequency_limit(text, r"^SEALANTS?\b(?!\s*-?\s*REPAIR)"),
        _metlife_ada_frequency_limit(page_word_lists, "D1351"),
    ):
        match = _METLIFE_FREQUENCY_PERIOD_RE.match(full or "")
        if match:
            return _clean_extracted(match.group(1)), _clean_extracted(match.group(2))
    return "", ""


def _metlife_sealants_limitations(page_word_lists, text=""):
    """Frequency Limit for D1351, kept through the period (YEAR, MONTHS, ...)."""
    period, _rest = _metlife_d1351_frequency_parts(page_word_lists, text)
    if period:
        return period
    text = _metlife_ada_frequency_limit(page_word_lists, "D1351")
    if not text:
        return ""
    kept = []
    for word in text.split():
        kept.append(word)
        token = word.strip(".,").casefold()
        if token == "year" or token.startswith("year"):
            break
    return _clean_extracted(" ".join(kept))


def _metlife_ada_age_limit(page_word_lists, code):
    """Age Limit for one Procedure Code in Search procedures by ADA codes.

    Last Date of Service is the next column and is not used.
    """
    target = str(code or "").strip().lower().rstrip("*")
    if not target:
        return ""
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        search_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if {"search", "procedures", "ada"} <= tokens:
                search_top = min(float(word.get("top", 0)) for word in row)
                break
        # Results pages repeat the column header without the search title.
        if search_top is None:
            search_top = _metlife_ada_table_top(words)
            if search_top is None:
                continue
        code_header = None
        age_header = None
        for row in rows:
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= search_top:
                continue
            for word in row:
                token = _word_token(word)
                word_x = float(word.get("x0", 0))
                word_top = float(word.get("top", 0))
                if token == "code" and code_header is None:
                    for other in words:
                        if _word_token(other) != "procedure":
                            continue
                        if abs(float(other.get("x0", 0)) - word_x) > 20:
                            continue
                        if not (0 < word_top - float(other.get("top", 0)) <= 40):
                            continue
                        code_header = word
                        break
                if token == "age" and age_header is None:
                    for other in words:
                        if _word_token(other) != "limit":
                            continue
                        if abs(float(other.get("x0", 0)) - word_x) > 20:
                            continue
                        if not (0 < float(other.get("top", 0)) - word_top <= 40):
                            continue
                        age_header = word
                        break
        if code_header is None or age_header is None:
            continue
        age_x = float(age_header.get("x0", 0))
        age_top = float(age_header.get("top", 0))
        right_edge = None
        for word in words:
            x0 = float(word.get("x0", 0))
            if x0 <= float(age_header.get("x1", 0)) + 2:
                continue
            if abs(float(word.get("top", 0)) - age_top) > 24:
                continue
            if right_edge is None or x0 < right_edge:
                right_edge = x0
        left = age_x - 4
        right = right_edge - 4 if right_edge is not None else left + 120
        code_x = float(code_header.get("x0", 0))
        code_top = float(code_header.get("top", 0))
        procedures = []
        for word in words:
            token = _word_token(word)
            if not re.fullmatch(r"d\d{4}\*?", token):
                continue
            if abs(float(word.get("x0", 0)) - code_x) > 40:
                continue
            if float(word.get("top", 0)) <= code_top:
                continue
            procedures.append(word)
        procedures.sort(key=lambda word: float(word.get("top", 0)))
        for index, word in enumerate(procedures):
            if _word_token(word).rstrip("*") != target:
                continue
            this_top = float(word.get("top", 0))
            prev_top = (
                float(procedures[index - 1].get("top", 0)) if index else code_top
            )
            next_top = (
                float(procedures[index + 1].get("top", 0))
                if index + 1 < len(procedures)
                else this_top + 80
            )
            top_lo = (prev_top + this_top) / 2
            top_hi = (this_top + next_top) / 2
            chosen = [
                other
                for other in words
                if top_lo < float(other.get("top", 0)) < top_hi
                and left <= float(other.get("x0", 0)) < right
            ]
            chosen.sort(
                key=lambda other: (
                    float(other.get("top", 0)),
                    float(other.get("x0", 0)),
                )
            )
            text = _clean_extracted(
                " ".join(str(other.get("text") or "").strip() for other in chosen)
            )
            if text:
                return text
    return ""


def _metlife_fluoride_age_limit(page_word_lists):
    """Age Limit for procedure code D1206 in the ADA code search table."""
    return _metlife_ada_age_limit(page_word_lists, "D1206")


def _metlife_d1351_text_after_year(page_word_lists):
    """Text after YEAR in the D1351 Frequency Limit."""
    text = _metlife_ada_frequency_limit(page_word_lists, "D1351")
    if not text:
        return ""
    words = text.split()
    for index, word in enumerate(words):
        token = word.strip(".,").casefold()
        if token == "year" or token.startswith("year"):
            return _clean_extracted(" ".join(words[index + 1 :]))
    return ""


def _metlife_sealants_age_limit(page_word_lists):
    """Age Limit for procedure code D1351 in the ADA code search table."""
    return _metlife_ada_age_limit(page_word_lists, "D1351")


def _metlife_perm_molars_only(page_word_lists, text=""):
    """Perm Molars only?: text after the period in the D1351 Frequency Limit."""
    period, rest = _metlife_d1351_frequency_parts(page_word_lists, text)
    if period:
        return rest
    return _metlife_d1351_text_after_year(page_word_lists)


def _metlife_annual_deductible_value(page_word_lists, label, column="individual"):
    """Amount under Individual or Family in Annual Deductible."""
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        header_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "annual" in tokens and "deductible" in tokens:
                header_top = min(float(word.get("top", 0)) for word in row)
                break
        if header_top is None:
            continue
        end_top = header_top + 400
        for row in rows:
            top = min(float(word.get("top", 0)) for word in row)
            if top <= header_top + 8:
                continue
            tokens = {_word_token(word) for word in row}
            if "covered" in tokens and "services" in tokens:
                end_top = top
                break
        section = [
            word
            for word in words
            if header_top < float(word.get("top", 0)) < end_top
        ]
        individual = next(
            (word for word in section if _word_token(word) == "individual"),
            None,
        )
        family = next(
            (word for word in section if _word_token(word) == "family"),
            None,
        )
        if column == "family":
            if family is None:
                continue
            left_limit = float(family.get("x0", 0))
            right_limit = left_limit + 700
        else:
            if individual is None:
                continue
            left_limit = float(individual.get("x0", 0))
            right_limit = (
                float(family.get("x0", 0)) - 4
                if family is not None
                else left_limit + 700
            )
        labels = [
            word
            for word in section
            if _word_token(word) == label
            and left_limit < float(word.get("x0", 0)) < right_limit
        ]
        labels.sort(key=lambda word: float(word.get("top", 0)))
        for item in labels:
            amount = _metlife_amount_above(section, item)
            if amount:
                return amount
    return ""


def _metlife_individual_deductible(page_word_lists):
    """Total for Individual under Annual Deductible."""
    return _metlife_annual_deductible_value(page_word_lists, "total")


def _metlife_individual_deductible_remaining(page_word_lists):
    """Remaining for Individual under Annual Deductible."""
    return _metlife_annual_deductible_value(page_word_lists, "remaining")


def _metlife_family_deductible(page_word_lists):
    """Total for Family under Annual Deductible."""
    return _metlife_annual_deductible_value(page_word_lists, "total", column="family")


def _metlife_family_deductible_remaining(page_word_lists):
    """Remaining for Family under Annual Deductible."""
    return _metlife_annual_deductible_value(
        page_word_lists, "remaining", column="family"
    )


def _metlife_deductible_applies_to(page_word_lists):
    """First line starting with "*" below the Annual Deductible heading.

    The "*" marker is dropped. Wrapped lines after it are not included. The
    search stops at the Covered Services table.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        header_index = None
        for index, row in enumerate(rows):
            tokens = {_word_token(word) for word in row}
            if "annual" in tokens and "deductible" in tokens:
                header_index = index
                break
        if header_index is None:
            continue
        for row in rows[header_index + 1 :]:
            tokens = {_word_token(word) for word in row}
            if ("covered" in tokens and "services" in tokens) or (
                "procedure" in tokens and "category" in tokens
            ):
                break
            row = sorted(row, key=lambda word: float(word.get("x0", 0)))
            line = " ".join(str(word.get("text") or "").strip() for word in row)
            if not line.startswith("*"):
                continue
            text = _clean_extracted(line.lstrip("*").strip())
            if text:
                return text
    return ""


_METLIFE_NO_DEDUCTIBLE_RE = re.compile(
    r"\bthere\s+is\s+no\s+deductible\b", re.IGNORECASE
)
_METLIFE_ORTHO_NOT_COVERED_RE = re.compile(
    r"\borthodontics\s+is\s+not\s+covered\b", re.IGNORECASE
)
METLIFE_NO_DEDUCTIBLE_VALUE = "$0.00"
METLIFE_ORTHO_NOT_COVERED_VALUE = "Not Covered"


def _metlife_fill_plan_without(text, found):
    """Fill fields a plan has no value for, from the plan's own wording.

    "There is no deductible for this plan type" sets the four deductible
    amounts to $0.00. "Orthodontics is not covered under this plan" sets all
    five ortho fields to Not Covered.
    Values already read from the PDF are kept.
    """
    if _METLIFE_NO_DEDUCTIBLE_RE.search(text or ""):
        for key in (
            "individual_deductible",
            "individual_deductible_met",
            "family_deductible",
            "family_deductible_met",
        ):
            found.setdefault(key, METLIFE_NO_DEDUCTIBLE_VALUE)
    if _METLIFE_ORTHO_NOT_COVERED_RE.search(text or ""):
        for key in (
            "orthodontics_coverage",
            "ortho_age_limits",
            "ortho_lifetime_max",
            "ortho_ltm_remaining",
            "ortho_deductible",
        ):
            found.setdefault(key, METLIFE_ORTHO_NOT_COVERED_VALUE)


def _metlife_benefit_period_year(page_word_lists):
    """Calendar or Fiscal Year from Plan Provisions, Benefit Period, Start Date.

    Start Date 01/01/2026 becomes 01/01 - 12/31. The header Start Date and the
    Benefit Period End Date are not used.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        for index, row in enumerate(rows):
            tokens = {_word_token(word) for word in row}
            if "benefit" not in tokens or "period" not in tokens:
                continue
            header_top = min(float(word.get("top", 0)) for word in row)
            if header_top <= provisions_top:
                continue
            for later in rows[index + 1 :]:
                later_top = min(float(word.get("top", 0)) for word in later)
                # Start Date can sit at the top of the next page.
                if later_top - header_top > 220:
                    break
                later_tokens = {_word_token(word) for word in later}
                if "start" not in later_tokens or "date" not in later_tokens:
                    continue
                date_word = next(word for word in later if _word_token(word) == "date")
                right = [
                    word
                    for word in later
                    if float(word.get("x0", 0)) >= float(date_word.get("x1", 0)) - 1
                ]
                right.sort(key=lambda word: float(word.get("x0", 0)))
                for word in right:
                    formatted = _format_mmddyyyy(str(word.get("text") or ""))
                    if not formatted:
                        continue
                    label = _anniversary_year_label(formatted[:5])
                    if label:
                        return label
    return ""


def _metlife_missing_tooth_clause(page_word_lists):
    """Missing Tooth Clause is the opposite of benefits for teeth lost before the effective date.

    A PDF answer of Yes becomes No. A PDF answer of No becomes Yes.
    The congenital-teeth question is not used.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    needed = {"teeth", "lost", "prior", "effective", "date", "benefits", "available"}
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            row_tokens = {_word_token(word).rstrip(":") for word in row}
            window = list(row)
            # A narrow print wraps "effective date: Yes" onto the next line.
            # Do not pull in the congenital question under a complete row.
            if not needed <= row_tokens and index + 1 < len(rows):
                next_row = rows[index + 1]
                next_top = min(float(word.get("top", 0)) for word in next_row)
                next_tokens = {_word_token(word).rstrip(":") for word in next_row}
                if next_top - row_top <= 28 and "congenital" not in next_tokens:
                    window.extend(next_row)
            tokens = {_word_token(word).rstrip(":") for word in window}
            if "congenital" in tokens or not needed <= tokens:
                continue
            date_words = [
                word for word in window if _word_token(word).rstrip(":") == "date"
            ]
            if not date_words:
                continue
            date_word = max(date_words, key=lambda word: float(word.get("x0", 0)))
            answers = [
                word
                for word in window
                if float(word.get("x0", 0)) >= float(date_word.get("x1", 0)) - 1
                and _word_token(word).rstrip(":") in {"yes", "no"}
            ]
            answers.sort(key=lambda word: float(word.get("x0", 0)))
            if not answers:
                continue
            answer = _word_token(answers[0])
            if answer == "yes":
                return "No"
            if answer == "no":
                return "Yes"
    return ""


def _metlife_ortho_age_limits(page_word_lists):
    """Age Limits from Plan Provisions, Maximum age for orthodontics.

    Orthodontics may sit on the next line. The value is the text to the right
    of that key, including the following value lines. The next left-side key
    is not included.
    """
    original_pages = page_word_lists
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        # The orthodontics age block can be two pages below Plan Provisions.
        if provisions_top is None:
            provisions_top = -1
        key_index = None
        value_left = None
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            # Key column: words before the first wide gap. Large-scale prints
            # start the value column left of x=580.
            left = _metlife_key_words(row)
            tokens = {_word_token(word) for word in left}
            if not {"maximum", "age", "for"} <= tokens:
                continue
            if index + 1 >= len(rows):
                continue
            next_left = _metlife_key_words(rows[index + 1])
            if "orthodontics" not in {_word_token(word) for word in next_left}:
                continue
            key_index = index
            value_left = max(float(word.get("x1", 0)) for word in left) + 8
            break
        if key_index is None:
            continue
        value_words = []
        prev_top = min(float(word.get("top", 0)) for word in rows[key_index])
        for offset, row in enumerate(rows[key_index:]):
            row_top = min(float(word.get("top", 0)) for word in row)
            if offset and row_top - prev_top > 40:
                break
            left_words = [
                word for word in row if float(word.get("x0", 0)) < value_left - 40
            ]
            if offset and left_words:
                left_tokens = {_word_token(word) for word in left_words}
                if not (offset == 1 and left_tokens == {"orthodontics"}):
                    break
            value_words.extend(
                word
                for word in row
                if float(word.get("x0", 0)) >= value_left - 4
            )
            prev_top = row_top
        value_words.sort(
            key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0)))
        )
        text = _clean_extracted(
            " ".join(str(word.get("text") or "") for word in value_words)
        )
        if text:
            return text
    # Narrow prints wrap the key over three lines, and some prints place the
    # block on a later page than the Plan Provisions heading.
    return _metlife_provision_value(original_pages, "maximum age for orthodontics")


def _metlife_paid_at_prep_or_seat(page_word_lists):
    """Paid at Prep or Seat Date from Plan Provisions, Basis of payment.

    The value is the text to the right of that key. The next left-side key
    is not included.
    """
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        key_index = None
        value_left = None
        key_rows = 1
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            left = [word for word in row if float(word.get("x0", 0)) < 580]
            tokens = {_word_token(word) for word in left}
            if "basis" not in tokens:
                continue
            basis_word = min(
                (word for word in left if _word_token(word) == "basis"),
                key=lambda word: float(word.get("x0", 0)),
            )
            basis_x = float(basis_word.get("x0", 0))
            window_left = list(left)
            key_rows = 1
            if "payment" not in tokens and index + 1 < len(rows):
                nxt = rows[index + 1]
                nxt_top = min(float(word.get("top", 0)) for word in nxt)
                nxt_left = [
                    word
                    for word in nxt
                    if basis_x - 4 <= float(word.get("x0", 0)) <= basis_x + 160
                ]
                nxt_tokens = {_word_token(word) for word in nxt_left}
                if nxt_top - row_top <= 24 and "payment" in nxt_tokens:
                    window_left.extend(nxt_left)
                    key_rows = 2
            if "payment" not in {_word_token(word) for word in window_left}:
                continue
            key_words = [
                word
                for word in window_left
                if _word_token(word) in {"basis", "of", "payment"}
                and basis_x - 4 <= float(word.get("x0", 0)) <= basis_x + 160
            ]
            if not key_words:
                continue
            key_index = index
            value_left = max(float(word.get("x1", 0)) for word in key_words) + 8
            break
        if key_index is None:
            continue
        value_words = []
        prev_top = min(float(word.get("top", 0)) for word in rows[key_index])
        for offset, row in enumerate(rows[key_index:]):
            row_top = min(float(word.get("top", 0)) for word in row)
            if offset and row_top - prev_top > 40:
                break
            left_words = [
                word for word in row if float(word.get("x0", 0)) < value_left - 40
            ]
            # The wrapped "payment" word is part of the key, not the next key.
            if offset >= key_rows and left_words:
                break
            value_words.extend(
                word
                for word in row
                if float(word.get("x0", 0)) >= value_left - 4
            )
            prev_top = row_top
        value_words.sort(
            key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0)))
        )
        text = _clean_extracted(
            " ".join(str(word.get("text") or "") for word in value_words)
        )
        if text:
            return text
    # The Plan Provisions heading can end one page while Basis of payment
    # starts the next.
    return _metlife_provision_value(page_word_lists, "basis of payment")


def _metlife_waiting_periods(page_word_lists):
    """Waiting Periods from Plan Provisions, Waiting Period, Basic and Preventive Care.

    The Major waiting period on the next line is not used.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        for row in rows:
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            def _tok(word):
                return _word_token(word).rstrip(":")

            basic_words = [word for word in row if _tok(word) == "basic"]
            if not basic_words:
                continue
            basic = min(basic_words, key=lambda word: float(word.get("x0", 0)))
            basic_x = float(basic.get("x0", 0))
            tokens = {_tok(word) for word in row}
            if not {"preventive", "care"} <= tokens:
                continue
            key_tokens = {
                _tok(word)
                for word in row
                if float(word.get("x0", 0)) < basic_x
            }
            if "waiting" not in key_tokens:
                continue
            if "period" not in key_tokens:
                # "Waiting" / "Period" wraps, and the value stays on the first line.
                period_wrapped = False
                row_index = rows.index(row)
                if row_index + 1 < len(rows):
                    nxt = rows[row_index + 1]
                    nxt_top = min(float(word.get("top", 0)) for word in nxt)
                    if nxt_top - row_top <= 24 and any(
                        _tok(word) == "period" and float(word.get("x0", 0)) < basic_x
                        for word in nxt
                    ):
                        period_wrapped = True
                if not period_wrapped:
                    continue
            care_words = [word for word in row if _tok(word) == "care"]
            care = max(care_words, key=lambda word: float(word.get("x0", 0)))
            right = [
                word
                for word in row
                if float(word.get("x0", 0)) >= float(care.get("x1", 0)) - 1
            ]
            right.sort(key=lambda word: float(word.get("x0", 0)))
            text = _clean_extracted(
                " ".join(str(word.get("text") or "") for word in right)
            )
            if text:
                return text
    return ""


def _metlife_coordination_of_benefits(page_word_lists):
    """Coordination of Benefits from Plan Provisions, Coordination of Benefits Rule.

    The answer after "Coordination of Benefits with any other dental plan:" is
    mapped: Regular COB becomes Standard, and non dup stays non dup.
    """
    page_word_lists = _metlife_with_next_page(page_word_lists)
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            dental_words = [word for word in row if _word_token(word) == "dental"]
            if not dental_words:
                continue
            dental = min(dental_words, key=lambda word: float(word.get("x0", 0)))
            plan_words = [
                word
                for word in row
                if _word_token(word) == "plan"
                and float(word.get("x0", 0)) >= float(dental.get("x1", 0)) - 2
            ]
            if not plan_words:
                continue
            plan_word = min(plan_words, key=lambda word: float(word.get("x0", 0)))
            plan_x = float(plan_word.get("x0", 0))
            key_tokens = {
                _word_token(word)
                for word in row
                if float(word.get("x0", 0)) < plan_x
            }
            # "Rule" stays on this line, or wraps onto the next line.
            if not {"coordination", "benefits"} <= key_tokens:
                continue
            right = [
                word
                for word in row
                if float(word.get("x0", 0)) >= float(plan_word.get("x1", 0)) - 1
            ]
            if index + 1 < len(rows):
                next_row = rows[index + 1]
                next_top = min(float(word.get("top", 0)) for word in next_row)
                if next_top - row_top <= 36:
                    right.extend(next_row)
            right.sort(key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0))))
            text = _clean_extracted(
                " ".join(str(word.get("text") or "") for word in right)
            )
            normalized = re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()
            compact = normalized.replace(" ", "")
            if "non dup" in normalized or "nondup" in compact:
                return "non dup"
            # "Regular COB" and "Birthday rule, Regular" with COB on the next line.
            if "regular cob" in normalized or "cob" in normalized.split():
                return "Standard"
    return ""


def _metlife_fillings_downgrade(page_word_lists):
    """Fillings Downgrade from Plan Provisions, Alternate Benefits.

    The value that contains "composite fillings" ends in Yes or No.
    """
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        key_index = None
        value_left = None
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            benefit_words = [
                word for word in row if _word_token(word) == "benefits"
            ]
            alternate_words = [
                word for word in row if _word_token(word) == "alternate"
            ]
            if not benefit_words or not alternate_words:
                continue
            key_benefit = min(benefit_words, key=lambda word: float(word.get("x0", 0)))
            key_alternate = min(
                alternate_words, key=lambda word: float(word.get("x0", 0))
            )
            if abs(float(key_benefit.get("x0", 0)) - float(key_alternate.get("x0", 0))) > 160:
                continue
            key_index = index
            value_left = (
                max(float(key_benefit.get("x1", 0)), float(key_alternate.get("x1", 0)))
                + 8
            )
            break
        if key_index is None:
            continue
        value_words = []
        for row in rows[key_index:]:
            if row is not rows[key_index]:
                if any(float(word.get("x0", 0)) < value_left - 40 for word in row):
                    break
            value_words.extend(
                word
                for word in row
                if float(word.get("x0", 0)) >= value_left - 4
            )
        value_words.sort(
            key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0)))
        )
        tokens = [_word_token(word) for word in value_words]
        for index, token in enumerate(tokens):
            if token != "composite" or index + 1 >= len(tokens):
                continue
            if tokens[index + 1] != "fillings":
                continue
            for later in tokens[index + 2 :]:
                if later == "this":
                    break
                if later in {"yes", "no"}:
                    return "Yes" if later == "yes" else "No"
    # "Alternate" / "Benefits" wrapped onto two lines, or a later page.
    return _metlife_alternate_benefit_answer(page_word_lists, r"composite\s+fillings")


def _metlife_crowns_downgrade(page_word_lists):
    """Crowns Downgrade from Plan Provisions, Alternate Benefits.

    The value for porcelain or veneer crowns on bicuspid teeth ends in Yes or No.
    The porcelain or veneer materials sentence is not used.
    """
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        key_index = None
        value_left = None
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            benefit_words = [word for word in row if _word_token(word) == "benefits"]
            alternate_words = [
                word for word in row if _word_token(word) == "alternate"
            ]
            if not benefit_words or not alternate_words:
                continue
            key_benefit = min(benefit_words, key=lambda word: float(word.get("x0", 0)))
            key_alternate = min(
                alternate_words, key=lambda word: float(word.get("x0", 0))
            )
            if abs(float(key_benefit.get("x0", 0)) - float(key_alternate.get("x0", 0))) > 160:
                continue
            key_index = index
            value_left = (
                max(float(key_benefit.get("x1", 0)), float(key_alternate.get("x1", 0)))
                + 8
            )
            break
        if key_index is None:
            continue
        value_words = []
        for row in rows[key_index:]:
            if row is not rows[key_index]:
                if any(float(word.get("x0", 0)) < value_left - 40 for word in row):
                    break
            value_words.extend(
                word
                for word in row
                if float(word.get("x0", 0)) >= value_left - 4
            )
        value_words.sort(
            key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0)))
        )
        tokens = [_word_token(word) for word in value_words]
        for index, token in enumerate(tokens):
            if token != "crowns":
                continue
            saw_bicuspid = False
            for later in tokens[index + 1 :]:
                if later == "this":
                    break
                if later == "bicuspid":
                    saw_bicuspid = True
                    continue
                if saw_bicuspid and later in {"yes", "no"}:
                    return "Yes" if later == "yes" else "No"
    # "Alternate" / "Benefits" wrapped onto two lines, or a later page.
    return _metlife_alternate_benefit_answer(
        page_word_lists, r"crowns(?:(?!this plan).)*?bicuspid"
    )


def _metlife_key_words(row, gap=30):
    """Words of a key/value row before the first wide gap (the key column)."""
    ordered = sorted(row, key=lambda word: float(word.get("x0", 0)))
    kept = []
    for word in ordered:
        if kept:
            prev_right = float(kept[-1].get("x1", kept[-1].get("x0", 0)))
            if float(word.get("x0", 0)) - prev_right > gap:
                break
        kept.append(word)
    return kept


def _metlife_d4910_combined(page_word_lists):
    """Frequency of D4910 combined with D1110 from Plan Provisions.

    The key is Cleanings and Periodontal Maintenance. Maintenance may sit on
    the next line. The value is the text to the right of that key.
    """
    for words in page_word_lists or []:
        rows = _cluster_word_rows(words)
        provisions_top = None
        for row in rows:
            tokens = {_word_token(word) for word in row}
            if "plan" in tokens and "provisions" in tokens:
                provisions_top = min(float(word.get("top", 0)) for word in row)
                break
        if provisions_top is None:
            continue
        key_index = None
        value_left = None
        for index, row in enumerate(rows):
            row_top = min(float(word.get("top", 0)) for word in row)
            if row_top <= provisions_top:
                continue
            left = _metlife_key_words(row)
            tokens = {_word_token(word) for word in left}
            if not {"cleanings", "periodontal"} <= tokens:
                continue
            key_index = index
            value_left = max(float(word.get("x1", 0)) for word in left) + 8
            break
        if key_index is None:
            continue
        value_words = []
        prev_top = min(float(word.get("top", 0)) for word in rows[key_index])
        for offset, row in enumerate(rows[key_index:]):
            row_top = min(float(word.get("top", 0)) for word in row)
            if offset and row_top - prev_top > 40:
                break
            left_words = [
                word for word in row if float(word.get("x0", 0)) < value_left - 40
            ]
            if offset and left_words:
                left_tokens = {_word_token(word) for word in left_words}
                if not (offset == 1 and left_tokens == {"maintenance"}):
                    break
            value_words.extend(
                word
                for word in row
                if float(word.get("x0", 0)) >= value_left - 4
            )
            prev_top = row_top
        value_words.sort(
            key=lambda word: (float(word.get("top", 0)), float(word.get("x0", 0)))
        )
        text = _clean_extracted(
            " ".join(str(word.get("text") or "") for word in value_words)
        )
        if text:
            return text
    # Narrow prints put Cleanings / Periodontal / Maintenance on three lines,
    # and some prints place the block on a later page than the heading.
    return _metlife_provision_value(
        page_word_lists, "cleanings and periodontal maintenance"
    )


def _metlife_provision_entries(page_word_lists):
    """Plan Provisions as (key, value) text pairs, read from the layout itself.

    MetLife prints this section in a key column and a value column, but the
    column positions change with the print width. A narrow print also wraps
    one key over several lines ("Maximum age" / "for" / "orthodontics"), and
    the section can continue on the next page, away from its heading.

    The key column is where rows start. The value column is where rows with no
    key words start. A new entry starts at a key row after a value-only row or
    after a gap wider than a line. Keys are lowercase words joined by spaces.
    """
    rows = []  # (page_index, top, words)
    offset = 0.0
    for page_index, words in enumerate(page_word_lists or []):
        page_rows = _cluster_word_rows(words)
        for row in page_rows:
            top = offset + min(float(word.get("top", 0)) for word in row)
            rows.append((page_index, top, sorted(row, key=lambda w: float(w.get("x0", 0)))))
        if page_rows:
            offset += max(float(word.get("top", 0)) for word in words) + 8
    start = None
    for index, (_page, _top, row) in enumerate(rows):
        tokens = [_word_token(word) for word in row]
        if len(tokens) <= 3 and "plan" in tokens and "provisions" in tokens:
            start = index + 1
            break
        # OCR can split the heading: "Plan" and "provisions" 4pt apart.
        if tokens == ["plan"] and index + 1 < len(rows):
            next_page, next_top, next_row = rows[index + 1]
            next_tokens = [_word_token(word) for word in next_row]
            if next_page == _page and next_top - _top <= 8 and next_tokens == ["provisions"]:
                start = index + 2
                break
    if start is None:
        return []
    section = rows[start:start + 120]
    if len(section) < 3:
        return []
    starts = [round(float(row[0].get("x0", 0))) for _p, _t, row in section[:40]]
    key_x = Counter(starts).most_common(1)[0][0]
    # The value column starts after the wide gap that follows the key words.
    value_starts = []
    for _p, _t, row in section[:40]:
        if abs(float(row[0].get("x0", 0)) - key_x) > 5:
            continue
        for left, right in zip(row, row[1:]):
            if float(right.get("x0", 0)) - float(left.get("x1", left.get("x0", 0))) > 20:
                value_starts.append(round(float(right.get("x0", 0))))
                break
    if not value_starts:
        value_starts = [x for x in starts if x > key_x + 40]
    if not value_starts:
        return []
    value_x = Counter(value_starts).most_common(1)[0][0]
    gaps = [
        section[i][1] - section[i - 1][1]
        for i in range(1, len(section))
        if section[i][0] == section[i - 1][0] and section[i][1] > section[i - 1][1]
    ]
    # Wrapped value lines (Start/End Date, Major waiting period, Alternate
    # Benefits) outnumber entry breaks, so the median is the line pitch.
    line_gap = sorted(gaps)[len(gaps) // 2] if gaps else 20.0

    entries = []
    key_words, value_words = [], []
    prev = None  # (page_index, top, had_key)
    for page_index, top, row in section:
        row_text = " ".join(str(w.get("text") or "") for w in row)
        # Browser print header/footer: URL, "12/12/26, 12:08 AM", "4/5".
        if re.match(r"\s*(https?:/|\d{1,2}/\d{1,2}/\d{2,4},\s*\d{1,2}:\d{2}|\d+/\d+\s*$)", row_text):
            continue
        # DD INS column header row, repeated on each page.
        if [_word_token(word) for word in row] == ["provisions", "description"]:
            continue
        # The patient banner ("Cindy M Oldham XXXXXXX8265 Search Again")
        # starts the next portal page. Anything left of the key column is a
        # new block too.
        if re.search(r"X{3,}\d|search\s+again", row_text, re.IGNORECASE):
            break
        if float(row[0].get("x0", 0)) < key_x - 20:
            break
        row_key = [w for w in row if float(w.get("x0", 0)) < value_x - 5]
        row_value = [w for w in row if float(w.get("x0", 0)) >= value_x - 5]
        same_page_gap = (
            top - prev[1] if prev is not None and prev[0] == page_index else 0
        )
        if prev is not None and same_page_gap > 2.5 * line_gap:
            break
        new_entry = bool(row_key) and (
            prev is None
            or not prev[2]
            or prev[0] != page_index
            or same_page_gap > 1.5 * line_gap
        )
        if new_entry and key_words:
            entries.append((key_words, value_words))
            key_words, value_words = [], []
        key_words.extend(row_key)
        value_words.extend(row_value)
        prev = (page_index, top, bool(row_key))
    if key_words:
        entries.append((key_words, value_words))

    def as_text(words):
        return _clean_extracted(" ".join(str(w.get("text") or "") for w in words))

    return [
        (re.sub(r"[^a-z0-9]+", " ", as_text(key).lower()).strip(), as_text(value))
        for key, value in entries
    ]


def _metlife_provision_value(page_word_lists, key_phrase):
    """Value of the Plan Provisions entry whose key contains key_phrase."""
    for key, value in _metlife_provision_entries(page_word_lists):
        if key_phrase in key and value:
            return value
    return ""


def _metlife_alternate_benefit_answer(page_word_lists, pattern):
    """Yes/No answer for one Alternate Benefits sentence matched by pattern."""
    value = _metlife_provision_value(page_word_lists, "alternate benefits")
    match = re.search(
        pattern + r"(?:(?!this plan).)*?\b(yes|no)\b", value, re.IGNORECASE
    )
    if not match:
        return ""
    return "Yes" if match.group(1).lower() == "yes" else "No"


def _metlife_start_date(page_word_lists):
    """Date under Start Date. End Date is a different column label and is skipped."""
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "start" not in tokens or "date" not in tokens:
                continue
            start = next(word for word in row if _word_token(word) == "start")
            employer = next(
                (word for word in row if _word_token(word) == "employer"),
                None,
            )
            left = float(start.get("x0", 0)) - 4
            right = (
                float(employer.get("x0", 0)) - 6
                if employer is not None and float(employer.get("x0", 0)) > left + 20
                else left + 220
            )
            header_top = float(start.get("top", 0))
            for top, text in _column_lines(words, left, right, header_top):
                if top - header_top > 40:
                    break
                formatted = _format_mmddyyyy(text)
                if formatted:
                    return formatted
    return ""


_DD_INS_DATE_RE = re.compile(r"^\d{1,2}/\d{1,2}/\d{2,4}$")


def _dd_ins_id_token(token):
    token = str(token or "").strip(",;")
    if re.fullmatch(r"[A-Z0-9-]{4,}", token, re.IGNORECASE) and re.search(r"\d", token):
        return token
    return ""


def _dd_ins_member_table_row(text):
    """(Member ID, Group number) from the DD INS member table.

    The table reads:
        Member type  Date of birth  Member ID     Group number
        Subscriber   01/16/1989     115474241401  11291-00036
    On the row below the header, the Member ID follows the date of birth and
    the Group number follows the Member ID.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    for index, line in enumerate(lines):
        if not re.search(r"\bmember\s+id\b", line, re.IGNORECASE):
            continue
        for value_line in lines[index + 1:index + 4]:
            tokens = value_line.split()
            for pos, token in enumerate(tokens[:-1]):
                if not _DD_INS_DATE_RE.match(token):
                    continue
                member_id = _dd_ins_id_token(tokens[pos + 1])
                if not member_id:
                    continue
                group_number = ""
                if pos + 2 < len(tokens):
                    group_number = _dd_ins_id_token(tokens[pos + 2])
                return member_id, group_number
    return "", ""


def _dd_ins_inline_id(text, label_re):
    match = re.search(
        label_re + r"\s*[:#]\s*([A-Z0-9][A-Z0-9-]{3,})", str(text or ""), re.IGNORECASE
    )
    return match.group(1) if match else ""


def _dd_ins_member_id(text):
    """Member ID from "Member ID: X" or from the member table row."""
    return (
        _dd_ins_inline_id(text, r"\bmember\s+id")
        or _dd_ins_member_table_row(text)[0]
    )


def _dd_ins_group_number(text):
    """Group number from "Group number: X" or from the member table row."""
    return (
        _dd_ins_inline_id(text, r"\bgroup\s+(?:number|no\.?|#)")
        or _dd_ins_member_table_row(text)[1]
    )


_DD_INS_PHONE_RE = re.compile(
    r"(?:\bphone\b|\(?\b\d{3}\)?[\s.-]*\d{3}[\s.-]+\d{4}\b|\b1-\d{3}-)", re.IGNORECASE
)
_DD_INS_ADDRESS_STOP_RE = re.compile(
    r"payer\s+id|this\s+information|https?://|\d{1,2}/\d{1,2}/\d{2,4},", re.IGNORECASE
)
_DD_INS_ZIP_END_RE = re.compile(r"\b[A-Z]{2},?\s+\d{5}(?:-\d{4})?\b")


def _dd_ins_mailing_address(text):
    """Address from the "Claims mailing address" section.

        Claims mailing address
        Delta Dental Insurance Company      <- skipped (insurance name)
        P.O. Box 1809
        Alpharetta, GA 30023-1809
        Claim payer ID: 94276

    becomes "P.O. Box 1809, Alpharetta, GA 30023-1809". Reading starts at the
    second line of the block and stops at a phone number, the payer ID line,
    or after the ZIP code.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    for index, line in enumerate(lines):
        if not re.fullmatch(r"claims?\s+mailing\s+address\s*:?", line, re.IGNORECASE):
            continue
        block = [value for value in lines[index + 1:index + 8] if value]
        parts = []
        for value in block[1:]:
            phone = _DD_INS_PHONE_RE.search(value)
            if phone:
                value = value[:phone.start()].strip(" ,;:-")
            if _DD_INS_ADDRESS_STOP_RE.search(value):
                break
            if value:
                zip_end = _DD_INS_ZIP_END_RE.search(value)
                if zip_end:
                    value = value[:zip_end.end()]
                parts.append(value)
            if phone or _DD_INS_ZIP_END_RE.search(value):
                break
        address = ", ".join(parts)
        if address:
            return _clean_extracted(address)
    return ""


_DD_INS_PHONE_NUMBER_RE = re.compile(
    r"(?:\b1[\s.-]?)?\(?\b\d{3}\)?[\s.-]*\d{3}[\s.-]+\d{4}\b"
)


def _dd_ins_insurance_company_phone(text):
    """"Company, phone" from the "Claims mailing address" section.

        Claims mailing address
        Delta Dental Insurance Company      <- company (first line)
        P.O. Box 1809
        Alpharetta, GA 30023-1809
        1-800-521-2651                      <- phone (line above payer ID)
        Claim payer ID: 94276

    gives "Delta Dental Insurance Company, 1-800-521-2651". The phone is used
    only when the line above "Claim payer ID" has a phone number; otherwise
    the company name alone is returned.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    for index, line in enumerate(lines):
        if not re.fullmatch(r"claims?\s+mailing\s+address\s*:?", line, re.IGNORECASE):
            continue
        block = [value for value in lines[index + 1:index + 9] if value]
        if not block:
            continue
        company = _clean_extracted(block[0])
        phone = ""
        for previous, value in zip(block, block[1:]):
            if re.match(r"claim\s+payer\s+id\b", value, re.IGNORECASE):
                match = _DD_INS_PHONE_NUMBER_RE.search(previous)
                phone = match.group(0).strip() if match else ""
                break
        if company:
            return f"{company}, {phone}" if phone else company
    return ""


def _dd_ins_claim_payer_id(text):
    """Value after "Claim payer ID:" ("Claim payer ID: 94276" -> "94276")."""
    match = re.search(
        r"\bclaim\s+payer\s+id\s*[:#]?\s*([A-Z0-9][A-Z0-9-]*)",
        str(text or ""),
        re.IGNORECASE,
    )
    return match.group(1) if match else ""


def _dd_ins_group_name(text):
    """Value after "Group:" in the member header.

    "Group: Roper Technologies, Inc. - Roper Technologies, Inc. F1" becomes
    "Roper Technologies, Inc. - Roper Technologies, Inc.". Trailing F1/F98
    style tokens are markers drawn on the screenshot, not part of the name.
    """
    for line in str(text or "").splitlines():
        match = re.match(r"\s*group\s*:\s*(.+)", line, re.IGNORECASE)
        if not match:
            continue
        value = re.sub(r"(?:\s+F\d{1,3})+\s*$", "", match.group(1)).strip()
        if value:
            return _clean_extracted(value)
    return ""


_DD_INS_DATE_RANGE_RE = re.compile(
    r"\b(\d{1,2}/\d{1,2}/\d{4})\s*[-–]\s*(?:present\b|\d{1,2}/\d{1,2}/\d{4})",
    re.IGNORECASE,
)


def _dd_ins_member_eligibility_start(text):
    """Start date under "Member eligibility" ("07/18/2016 - present").

    Only a date range counts, so a date of birth on the same table row is
    not taken by mistake.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    for index, line in enumerate(lines):
        label = re.search(r"\bmember\s+eligibility\b", line, re.IGNORECASE)
        if not label:
            continue
        window = [line[label.end():]] + lines[index + 1:index + 4]
        for value in window:
            match = _DD_INS_DATE_RANGE_RE.search(value)
            if match:
                return _format_mmddyyyy(match.group(1))
    return ""


def _dd_ins_code_token_re(code):
    """Regex for a procedure code as printed or OCR'd at the start of a line.

    "D0120" can come out as "DO120" (letter O), "D0I20", or "00120" (the
    text layer of later pages prints D as 0).
    """
    code = str(code or "").strip().upper()
    lookalike = {"0": "[0Oo]", "1": "[1Il|]", "5": "[5S]", "8": "[8B]"}
    digits = "".join(lookalike.get(char, re.escape(char)) for char in code[1:])
    return re.compile(rf"^\s*[D0O]{digits}\b")


def _dd_ins_percent_after_code(rest):
    """Percentage after a code, skipping F-markers ("F23", "F5480%")."""
    rest = str(rest or "").replace("O", "0").replace("o", "0")
    for token in rest.split():
        glued = re.fullmatch(r"F(\d{3,5})%", token)
        if glued:
            # Marker run into the percent: F54 + 80%, F39 + 100%.
            digits = glued.group(1)
            if digits.endswith("100"):
                return "100%"
            return f"{int(digits[-2:])}%"
        if re.fullmatch(r"F\d{1,3}\.?", token):
            continue
        match = re.fullmatch(r"(\d{1,3})%", token.strip(".,:;«=»"))
        if match and int(match.group(1)) <= 100:
            return f"{int(match.group(1))}%"
    return ""


def _dd_ins_procedure_percent(text, code):
    """Contract benefit percentage for a procedure in Benefits search.

        D0120 100%
        Contract benefit level percentage covered by Delta Dental

    gives "100%" for "D0120". The percentage is on the code's own line; the
    first such line wins.
    """
    code_re = _dd_ins_code_token_re(code)
    for line in str(text or "").splitlines():
        match = code_re.match(line)
        if not match:
            continue
        percent = _dd_ins_percent_after_code(line[match.end():])
        if percent:
            return percent
    return ""


def _dd_ins_covered_answer(text, code):
    """"Covered" when the code's Benefits search block has a percentage,
    else "Not Covered"."""
    return "Covered" if _dd_ins_procedure_percent(text, code) else "Not Covered"


def _dd_ins_has_code(text, code):
    """True when a Benefits search block line starts with the code.

    The code tab list ("D8080 D8090 D910 D9223 D9230 D9310") is not a block:
    lines with three or more code-like tokens are skipped.
    """
    code_re = _dd_ins_code_token_re(code)
    for line in str(text or "").splitlines():
        if not code_re.match(line):
            continue
        if len(re.findall(r"(?<![0-9A-Za-z])[D0O][0-9O]{3,4}(?![0-9A-Za-z])", line)) >= 3:
            continue
        return True
    return False


_DD_INS_QUADS_NOTE = "Requires radiographs and periodontal charting"


def _dd_ins_quads_allowed(limitation):
    """Sentence of the D4341 Limitation that mentions "quads", else "No Limit".

    Only the word quad/quads counts; "once per quadrant" is a frequency, not
    a per-day quad count.
    """
    sentences = re.split(r"(?<=\.)\s+", str(limitation or ""))
    answer = "No Limit"
    for sentence in sentences:
        if re.search(r"\bquads?\b", sentence, re.IGNORECASE):
            answer = _clean_extracted(sentence).rstrip(".")
            break
    # "Requires radiographs and periodontal charting." is added after it. OCR
    # can read the full stop before it as a comma, or drop it. "No Limit"
    # always carries the note, also when the PDF does not print it.
    requires = re.search(
        r"(?:^\s*|[.,;]\s+)([Rr]equires\b[^.]*)|\b(Requires\b[^.]*)", str(limitation or "")
    )
    if not requires:
        return f"{answer} - {_DD_INS_QUADS_NOTE}" if answer == "No Limit" else answer
    return f"{answer} - {_clean_extracted(requires.group(1) or requires.group(2))}"


def _dd_ins_limitation_codes(limitation):
    """Procedure codes named in a Limitation ("D1110, D1120" -> {...})."""
    return {code.upper() for code in re.findall(r"\bD\d{4}\b", str(limitation or ""), re.I)}


def _dd_ins_d4910_combined_d1110(d4910_limit):
    """"Yes" when the D4910 Limitation names D1110, else "No". Only the D4910
    box is read: the website gives the shared frequency there. "" when that
    box has no Limitation."""
    if not d4910_limit:
        return ""
    return "Yes" if "D1110" in _dd_ins_limitation_codes(d4910_limit) else "No"


def _dd_ins_crowns_downgrade(text):
    """Covered answer from D2740; D2751 when D2740 is not in the PDF.

    Blank when neither code has a Benefits search block.
    """
    for code in ("D2740", "D2751"):
        if _dd_ins_has_code(text, code):
            return _dd_ins_downgrade_answer(text, code)
    return ""


def _dd_ins_downgrade_answer(text, code):
    """"No Downgrade" when the code has a percentage (covered), else
    "Downgrade"."""
    return "No Downgrade" if _dd_ins_procedure_percent(text, code) else "Downgrade"


_DD_INS_DEDUCTIBLE_TYPES = tuple(
    f"{period} {who} Deductible"
    for period in ("Calendar", "Fiscal", "Carryover", "Contract", "Lifetime")
    for who in ("Individual", "Family")
)


def _dd_ins_ortho_deductible(text, page_word_lists):
    """Ortho Deductible from the Deductibles table.

    "Ded Apply to Ortho - Deductible $100.00 & Remaining $0.00" when a Deductible row
    lists Orthodontics as a Treatment type, with that row's Amount and
    Remaining; else "No Ded for Ortho". A Lifetime row is used before the
    others ("... - Lifetime Deductible $50.00 & Remaining $50.00"), an Individual row
    before a Family one. "" when the PDF has no Deductibles table.
    """
    if not re.search(r"^Deductibles\s*$", str(text or ""), re.IGNORECASE | re.MULTILINE):
        return ""
    ortho_types = [
        name
        for name in _DD_INS_DEDUCTIBLE_TYPES
        if re.search(
            r"\borthodontics?\b",
            _dd_ins_treatment_types(page_word_lists, name),
            re.IGNORECASE,
        )
    ]
    if not ortho_types:
        return "No Ded for Ortho"
    compact = re.sub(r"\s+", " ", str(text or ""))
    for name in sorted(
        ortho_types, key=lambda n: (not n.startswith("Lifetime"), " Individual " not in n)
    ):
        # Amount, then Used and Remaining when they are printed.
        row = re.search(
            rf"\b{re.escape(name)}\b[^$]{{0,200}}?({_MONEY_AMOUNT})"
            rf"(?:\s+{_MONEY_AMOUNT}\s+({_MONEY_AMOUNT}))?",
            compact,
            re.IGNORECASE,
        )
        if row:
            kind = "Lifetime " if name.startswith("Lifetime") else ""
            kind += "Family " if " Family " in name else ""
            remaining = f" & Remaining {row.group(2)}" if row.group(2) else ""
            return f"Ded Apply to Ortho - {kind}Deductible {row.group(1)}{remaining}"
    return "Ded Apply to Ortho"


def _dd_ins_procedure_subtext(text, code):
    """Text printed under a procedure's percentage in Benefits search.

        D8080 50%
        Contract benefit level percentage covered by Delta Dental ¹

    gives "Contract benefit level percentage covered by Delta Dental". The
    footnote mark (OCR reads it as "1", "U", "'" ...) and F-markers are
    dropped.
    """
    code_re = _dd_ins_code_token_re(code)
    lines = str(text or "").splitlines()
    for index, line in enumerate(lines):
        match = code_re.match(line)
        if not match or not _dd_ins_percent_after_code(line[match.end():]):
            continue
        for following in lines[index + 1:index + 4]:
            words = [
                word for word in following.split()
                if not re.fullmatch(r"F\d{1,3}\.?", word)
            ]
            if words and len(words[-1]) == 1 and len(words) > 1:
                words = words[:-1]
            cleaned = " ".join(words).strip(" .,:;")
            if cleaned:
                return cleaned
        return ""
    return ""


_DD_INS_ANY_CODE_RE = re.compile(r"^[D0O][0-9OoIl|]{4}\]?$")
# A procedure code inside limitation text, as the text layer garbles it:
# "DlllO" (D1110), "Dll20" (D1120), "04355" (D4355).
_DD_INS_GARBLED_CODE_RE = re.compile(r"(?<![\w/$.,])[D0]([0-9OoIl]{4})(?![\w/%])")
_DD_INS_CODE_DIGITS = str.maketrans("OoIl", "0011")


def _dd_ins_fix_codes(text):
    """Restore procedure codes the PDF text layer misprinted.

    A five-character word starting with D or 0 whose rest is digits or the
    look-alikes O/I/l becomes "D" plus four digits. OCR also drops a 1 from
    the cleaning codes: "D110, D120" is "D1110, D1120". D120 is only
    restored right after D1110, where it cannot be D0120.
    """
    fixed = _DD_INS_GARBLED_CODE_RE.sub(
        lambda match: "D" + match.group(1).translate(_DD_INS_CODE_DIGITS),
        str(text or ""),
    )
    fixed = re.sub(r"\bD110\b", "D1110", fixed)
    return re.sub(r"\b(D1110,?\s+(?:(?:and|or)\s+)?)D120\b", r"\1D1120", fixed)


def _dd_ins_procedure_limitation(page_word_lists, code, member_type=""):
    """Limitation column text for a procedure in Benefits search.

        D0120                                              100%
        Description        Limitation              Service date  Age limits
        Periodic oral ...  Benefit is limited to   06/09/2026,   None
        patient oral ...   two of any oral ...     12/05/2025,
                           a calendar year         12/13/2024,

    gives "Benefit is limited to two of any oral evaluation procedure within
    a calendar year".
    """
    # OCR runs "a 5 year period" together as "a5 year period".
    return re.sub(r"\ba(?=\d{1,2}\s+(?:year|month|day)\b)", "a ", _dd_ins_fix_codes(
        # Ends at the next header: Service date, or Tooth code when printed.
        _dd_ins_procedure_column(
            page_word_lists, code, "limitation", None, member_type
        )
    ))


def _dd_ins_procedure_comments(page_word_lists, code):
    """Comments text under a procedure in Benefits search.

        D7953
        Comments
        This procedure code could not be recognized.

    gives "This procedure code could not be recognized.". Reading stops at
    the next procedure code, a column header, or the page footer. A code at
    the bottom of a page can have its Comments at the top of the next page;
    the print footer/header rows between them are skipped.
    """
    code_re = _dd_ins_code_token_re(code)
    for words in _metlife_with_next_page(page_word_lists):
        rows = [
            sorted(row, key=lambda w: float(w.get("x0", 0)))
            for row in _cluster_word_rows(words)
        ]
        for index, row in enumerate(rows):
            if not code_re.match(str(row[0].get("text") or "")):
                continue
            parts = None
            for later in rows[index + 1:]:
                first = str(later[0].get("text") or "")
                row_text = " ".join(
                    str(w.get("text") or "")
                    for w in later
                    if not re.fullmatch(r"F\d{1,3}\.?", str(w.get("text") or ""))
                )
                if parts is None and _DD_INS_PRINT_ROW_RE.match(row_text):
                    continue
                if (
                    _DD_INS_ANY_CODE_RE.match(first)
                    or re.match(r"description\b|contract\s+benefit", row_text, re.IGNORECASE)
                    or _DD_INS_PRINT_ROW_RE.match(row_text)
                    # Footnote under the last block: "1" / "Amount does not
                    # apply to deductible" / "This information is based ...".
                    or re.match(
                        r"\d{1,2}$|amount\s+does\s+not\s+apply|this\s+information\s+is\s+based",
                        row_text.strip(),
                        re.IGNORECASE,
                    )
                ):
                    break
                if parts is None:
                    comment = re.match(r"comments?\b\s*:?\s*(.*)", row_text, re.IGNORECASE)
                    if comment:
                        parts = [comment.group(1)] if comment.group(1) else []
                    continue
                parts.append(row_text)
            comment_text = _clean_extracted(" ".join(parts or []))
            if comment_text:
                return _dd_ins_fix_codes(comment_text)
    return ""


def _dd_ins_procedure_age_limit(page_word_lists, code, member_type=""):
    """Age limits column for a procedure, as the form's age value.

    "Child up to and not including age 19" gives "18" (the last covered
    age). "Child up to age 16" / "through age 16" gives "16". "None" gives
    "No Age Limit". Other wording is kept as printed.
    """
    value = _dd_ins_procedure_column(
        page_word_lists, code, "age", "pre-approval", member_type
    )
    if not value:
        return ""
    below = re.search(r"\bnot\s+including\s+age\s*(\d{1,2})\b", value, re.IGNORECASE)
    if below:
        return str(int(below.group(1)) - 1)
    through = re.search(r"\b(?:up\s+to|through)\s+age\s*(\d{1,2})\b", value, re.IGNORECASE)
    if through:
        return through.group(1)
    if re.match(r"none\b", value, re.IGNORECASE):
        return "No Age Limit"
    return value


def _dd_ins_last_service_date(page_word_lists, code, member_type=""):
    """Most recent date in a procedure's Service date column.

    Returns (status, date): ("date", "06/09/2026"), ("none", "") when the
    column says "None", or ("", "") when the code or column is not found.
    """
    value = _dd_ins_procedure_column(
        page_word_lists, code, "service", "age", member_type
    )
    if not value:
        return "", ""
    dates = []
    for month, day, year in re.findall(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", value):
        dates.append((int(year), int(month), int(day)))
    if dates and not re.match(r"none\b", value, re.IGNORECASE):
        year, month, day = max(dates)
        return "date", f"{month:02d}/{day:02d}/{year}"
    if re.match(r"none\b", value, re.IGNORECASE):
        return "none", ""
    return "", ""


def _dd_ins_codes_value(code_values, separator=", "):
    """One value from several procedure codes.

    Codes with no value are left out. When every remaining code has the same
    value it is shown once ("100%"). Different values are shown per code:
    "D1110-100%, D1120-80%".
    """
    found = [(code, value) for code, value in code_values if value]
    if not found:
        return ""
    if len({value for _code, value in found}) == 1:
        return found[0][1]
    return separator.join("%s-%s" % (code, value) for code, value in found)


def _dd_ins_service_dates(page_word_lists, code, member_type=""):
    """Every date in a procedure's Service date column, newest first.

    Returns (status, dates): ("date", ["05/28/2026", "11/13/2024", ...]),
    ("none", []) when the column says "None", or ("", []) when the code or
    column is not found.
    """
    value = _dd_ins_procedure_column(
        page_word_lists, code, "service", "age", member_type
    )
    if not value:
        return "", []
    if re.match(r"none\b", value, re.IGNORECASE):
        return "none", []
    dates = sorted(
        {
            (int(year), int(month), int(day))
            for month, day, year in re.findall(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", value)
        },
        reverse=True,
    )
    if not dates:
        return "", []
    return "date", [f"{month:02d}/{day:02d}/{year}" for year, month, day in dates]


def _dd_ins_service_history(page_word_lists, codes, empty_label, member_type="", years=2):
    """History field from the Service date column of one or more codes.

    "DOS " then each code with its dates, newest first, codes joined with
    ", ": "DOS D0120 05/28/2026, 11/13/2024, D0150 12/19/2017". Each code
    keeps the dates within `years` years of its own latest date; years=None
    keeps every date. Codes whose Service date is "None" are left out; when
    no code has a date, empty_label.
    """
    seen = False
    parts = []
    for code in codes:
        status, dates = _dd_ins_service_dates(page_word_lists, code, member_type)
        if not status:
            continue
        seen = True
        if not dates:
            continue
        if years:
            latest = datetime.strptime(dates[0], "%m/%d/%Y").date()
            try:
                cutoff = latest.replace(year=latest.year - years)
            except ValueError:  # 29 February
                cutoff = latest.replace(year=latest.year - years, day=28)
            dates = [
                date for date in dates
                if datetime.strptime(date, "%m/%d/%Y").date() >= cutoff
            ]
        parts.append(f"{code} {', '.join(dates)}")
    if not seen:
        return ""
    return "DOS " + ", ".join(parts) if parts else empty_label


def _dd_ins_member_type(text):
    """Member type on the member table row ("Subscriber 01/16/1989 ...")."""
    match = re.search(
        r"^\s*(Subscriber|Spouse|Dependent|Child)\b\s+\d{1,2}/\d{1,2}/\d{4}",
        str(text or ""),
        re.IGNORECASE | re.MULTILINE,
    )
    return match.group(1).lower() if match else ""


def _dd_ins_block_fits_member(block_text, member_type):
    """False when a block is written for a different member group.

    Some codes have one block "For Subscriber and Spouse" and another "For
    Dependents". A block naming neither group fits everyone.
    """
    if not member_type:
        return True
    names_dependents = re.search(r"\bfor\s+dependents?\b", block_text, re.IGNORECASE)
    names_adults = re.search(r"\bfor\s+subscriber\b", block_text, re.IGNORECASE)
    if member_type in {"dependent", "child"}:
        return not (names_adults and not names_dependents)
    return not (names_dependents and not names_adults)


def _dd_ins_procedure_column(
    page_word_lists, code, header, next_header, member_type="", header_tail=()
):
    """Text of one column in a procedure's Benefits search table.

    The table header row reads "Description | Limitation | Utilization |
    Service date | Age limits | Pre-approval" (prints from before December
    2026 have no Utilization). Words from the header word `header` up to
    the header word `next_header` are read until the next procedure code or
    "Comments". F-markers drawn on the screenshot are skipped. The first
    block for the code that has this table wins.

    A block can start at the bottom of one page and continue on the next
    (heading on page 12, table on page 13), so rows run across pages and the
    browser print header/footer rows are skipped.

    When a code has blocks for different member groups ("For Subscriber and
    Spouse" / "For Dependents"), the block for member_type is used.

    next_header None ends the column at the nearest known header word
    (_DD_INS_COLUMN_HEADERS) to its right.
    header_tail lists the other words of a multi-word header ("code" in
    "Tooth code") so they are not taken as the next header.
    """
    blocks = _dd_ins_procedure_column_blocks(
        page_word_lists, code, header, next_header, header_tail
    )
    for block in blocks:
        if _dd_ins_block_fits_member(block, member_type):
            return block
    return blocks[0] if blocks else ""


# First words of the Benefits search table headers.
_DD_INS_COLUMN_HEADERS = {
    "description",
    "limitation",
    "utilization",  # added to the portal in December 2026
    "tooth",
    "service",
    "age",
    "pre-approval",
}


# The link is the last line of its cell; OCR can garble its end or read it
# twice, so everything from it on is dropped.
_DD_INS_VIEW_ALL_RE = re.compile(r"\bview\b[\s.|]*\ball\s+limitations\b.*$", re.IGNORECASE)


def _dd_ins_words_in_reading_order(words):
    """Text of one table cell, line by line.

    OCR boxes fit the letters, so "any" starts lower than "Benefit" on the
    same line. Words whose boxes overlap by half their height share a line.
    """
    def box(word):
        top = float(word.get("top", 0))
        return top, max(float(word.get("bottom", top + 6)), top + 1)

    lines = []  # [top, bottom, words]; top and bottom of the tallest word
    for word in sorted(words, key=lambda w: float(w.get("top", 0))):
        top, bottom = box(word)
        if lines:
            line = lines[-1]
            overlap = min(bottom, line[1]) - max(top, line[0])
            if overlap >= 0.5 * min(bottom - top, line[1] - line[0]):
                line[2].append(word)
                if bottom - top > line[1] - line[0]:
                    line[0], line[1] = top, bottom
                continue
        lines.append([top, bottom, [word]])
    return " ".join(
        str(word.get("text") or "")
        for line in lines
        for word in sorted(line[2], key=lambda w: float(w.get("x0", 0)))
    )


def _dd_ins_procedure_column_blocks(
    page_word_lists, code, header, next_header, header_tail=()
):
    """Column text of every block for a code, in page order."""
    found = []
    code_re = _dd_ins_code_token_re(code)
    page_rows = [
        (page_index, sorted(row, key=lambda w: float(w.get("x0", 0))))
        for page_index, words in enumerate(page_word_lists or [])
        for row in _cluster_word_rows(words)
    ]
    for index, (_page, row) in enumerate(page_rows):
        if not code_re.match(str(row[0].get("text") or "")):
            continue
        columns = None
        cell_words = {}  # page index -> words of the column on that page
        for page_index, later in page_rows[index + 1:]:
            tokens = [_word_token(word) for word in later]
            first = str(later[0].get("text") or "")
            row_text = " ".join(str(w.get("text") or "") for w in later)
            if _DD_INS_PRINT_ROW_RE.match(row_text):
                continue
            is_header = header in tokens and "description" in tokens
            if columns is None:
                if is_header:
                    described = later[tokens.index("description")]
                    if float(row[0].get("x0", 0)) > float(described.get("x0", 0)) + 20:
                        # A code that starts a wrapped Limitation line
                        # ("D4355, and D4910."), not a block heading.
                        break
                    start = later[tokens.index(header)]
                    if next_header:
                        end = next(
                            (w for w in later if _word_token(w) == next_header), None
                        )
                    else:
                        # Nearest known column header right of this one.
                        skip = {header, *header_tail}
                        end = next(
                            (
                                w
                                for w in later
                                if float(w.get("x0", 0)) > float(start.get("x1", 0))
                                and _word_token(w) in _DD_INS_COLUMN_HEADERS
                                and _word_token(w) not in skip
                            ),
                            None,
                        )
                    columns = (
                        float(start.get("x0", 0)),
                        float(end.get("x0", 0)) if end else float("inf"),
                    )
                elif _DD_INS_ANY_CODE_RE.match(first):
                    break
                continue
            if is_header:
                continue
            if (
                _DD_INS_ANY_CODE_RE.match(first)
                or re.match(
                    # "Limitations apply to: D1351, D1353" closes the table.
                    r"comments\b|contract\s+benefit|limitations\s+apply\s+to\s*:",
                    row_text,
                    re.IGNORECASE,
                )
            ):
                break
            left, right = columns
            if any(
                float(word.get("x0", 0)) < left - 4 < float(word.get("x1", 0)) + 2
                for word in later
            ):
                # Text running across the column edge is not table text
                # (a note typed onto the screenshot); table cells keep
                # inside their columns.
                continue
            cell_words.setdefault(page_index, []).extend(
                word
                for word in later
                if left - 4 <= float(word.get("x0", 0)) < right - 4
                and not re.fullmatch(r"F\d{1,3}\.?", str(word.get("text") or ""))
            )
        column_text = _clean_extracted(
            " ".join(
                _dd_ins_words_in_reading_order(cell_words[page_index])
                for page_index in sorted(cell_words)
            )
        )
        # Link under the Limitation text, not part of it.
        column_text = _clean_extracted(_DD_INS_VIEW_ALL_RE.sub(" ", column_text))
        if column_text:
            found.append(column_text)
    return found


def _dd_ins_procedure_tooth_code(page_word_lists, code, member_type=""):
    """Tooth Code column text for a procedure in Benefits search."""
    return _dd_ins_procedure_column(
        page_word_lists, code, "tooth", None, member_type, header_tail=("code",)
    )


_DD_INS_POPUP_MAX_PAGES = 6


def _ocr_page_words(page, config=""):
    """OCR words of one rendered pdfplumber page, in PDF points."""
    import pytesseract

    scale = 72.0 / _OCR_RESOLUTION
    image = page.to_image(resolution=_OCR_RESOLUTION).original
    data = pytesseract.image_to_data(
        image, config=config, output_type=pytesseract.Output.DICT
    )
    words = []
    for n, raw in enumerate(data.get("text") or []):
        token = str(raw or "").strip()
        if not token:
            continue
        left = float(data["left"][n]) * scale
        top = float(data["top"][n]) * scale
        words.append(
            {
                "text": token,
                "x0": left,
                "x1": left + float(data["width"][n]) * scale,
                "top": top,
                "bottom": top + float(data["height"][n]) * scale,
            }
        )
    return words


def _dd_ins_ocr_mailing_block(pdf_bytes, layout_pages):
    """Text of the "Claims mailing address" block, re-read with OCR.

    Whole-page OCR of a screenshot print can drop the large heading and the
    "PO Box" line. The block sits just above "Claim payer ID", so only that
    area is read again. Returns "" when the payer ID row is not found or OCR
    is not available.
    """
    target = None
    for page_index, words in enumerate(layout_pages or []):
        for row in _cluster_word_rows(words):
            tokens = [_word_token(word) for word in sorted(row, key=lambda w: float(w.get("x0", 0)))]
            if tokens[:3] == ["claim", "payer", "id"]:
                target = (page_index, min(float(word.get("top", 0)) for word in row))
                break
        if target:
            break
    if target is None:
        return ""
    page_index, top = target
    try:
        import pdfplumber
        import pytesseract

        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            page = pdf.pages[page_index]
            box = (0, max(0.0, top - 120), float(page.width) / 2, min(float(page.height), top + 14))
            image = page.crop(box).to_image(resolution=_OCR_RESOLUTION).original
            return pytesseract.image_to_string(image, config="--psm 6")
    except Exception as error:  # OCR is a best-effort fallback.
        logger.warning("DD INS mailing address OCR skipped: %s", error)
        return ""


def _dd_ins_popup_column(words, header, header_tail=(), width=200):
    """Column text under a header in a procedure pop-up ("Limitation | Age |
    Tooth code", since December 2026 "Limitations | Applies to | Utilization
    | Age | Tooth Code").

    The pop-up is a screenshot pasted over the page, so words come from OCR.
    Rows below the header are read until the CDT copyright line or a gap of
    more than 40pt. F-markers are skipped.
    """
    rows = [
        sorted(row, key=lambda w: float(w.get("x0", 0)))
        for row in _cluster_word_rows(words)
    ]
    for index, row in enumerate(rows):
        tokens = [_word_token(word) for word in row]
        if (
            header not in tokens
            or not {"limitation", "limitations"} & set(tokens)
            # The intro sentence above the table also has "limitation" and
            # "applies to"; every pop-up header row has Age.
            or "age" not in tokens
        ):
            continue
        start_pos = tokens.index(header)
        if any(
            start_pos + 1 + offset >= len(tokens)
            or tokens[start_pos + 1 + offset] != tail
            for offset, tail in enumerate(header_tail)
        ):
            continue
        left = float(row[start_pos].get("x0", 0)) - 4
        right = left + width
        prev_top = min(float(word.get("top", 0)) for word in row)
        parts = []
        for later in rows[index + 1:]:
            top = min(float(word.get("top", 0)) for word in later)
            if top - prev_top > 40:
                break
            if any(_word_token(word) == "current" for word in later):
                break
            prev_top = top
            parts.extend(
                str(word.get("text") or "")
                for word in later
                if left <= float(word.get("x0", 0)) < right
                and not re.fullmatch(r"F\d{1,3}\.?", str(word.get("text") or ""))
            )
        text = _clean_extracted(" ".join(parts))
        if text:
            return text
    return ""


def _dd_ins_popup_pages(pdf_bytes, page_word_lists, code):
    """OCR words of pages holding a pop-up screenshot for one code.

    A page qualifies when its text layer shows only this procedure code and
    it carries an image. The pop-up title is not trusted (OCR reads D1351 as
    "[D155]"), so the code comes from the page text.
    """
    code_re = _dd_ins_code_token_re(code)
    candidates = []
    for index, words in enumerate(page_word_lists or []):
        codes = [
            str(word.get("text") or "")
            for word in words or []
            if _DD_INS_ANY_CODE_RE.match(str(word.get("text") or ""))
        ]
        if codes and all(code_re.match(text) for text in codes):
            candidates.append(index)
    if not candidates:
        return []
    try:
        import pdfplumber
        import pytesseract  # noqa: F401
    except ImportError:
        return []
    pages = []
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            chosen = [
                i for i in candidates if i < len(pdf.pages) and pdf.pages[i].images
            ][:_DD_INS_POPUP_MAX_PAGES]
            for index in chosen:
                pages.append(_ocr_page_words(pdf.pages[index], config="--psm 6"))
    except Exception:
        return pages
    return pages


def _dd_ins_popup_tooth_code(popup_pages, code=""):
    """Tooth code values from procedure pop-ups.

    A pop-up whose "Applies to" column lists codes but not `code` belongs to
    another procedure and is skipped.

    Pop-ups with the same value give it once. Different values (one pop-up
    per member age group) are joined with "; " in page order.
    """
    values = []
    for words in popup_pages or []:
        applies_to = _dd_ins_limitation_codes(
            _dd_ins_fix_codes(
                _dd_ins_popup_column(words, "applies", header_tail=("to",), width=110)
            )
        )
        if code and applies_to and code not in applies_to:
            continue
        value = _dd_ins_popup_column(words, "tooth", header_tail=("code",))
        if value and value not in values:
            values.append(value)
    return "; ".join(values)


def _dd_ins_fmx_pano_shared(limitation):
    """Yes when the FMX limitation names both D0210 and D0330, else No.

    "Benefit is limited to either one (D0210) intraoral complete series, or
    (D0330) panoramic ..." gives Yes. No limitation text gives blank.
    """
    limitation = str(limitation or "")
    if not limitation.strip():
        return ""
    has_fmx = re.search(r"\bD0210\b", limitation, re.IGNORECASE)
    has_pano = re.search(r"\bD0330\b", limitation, re.IGNORECASE)
    return "Yes" if has_fmx and has_pano else "No"


def _dd_ins_included_answer(description):
    """Yes when a Plan provisions description says "included", else No.

    "Benefits for prior extractions and missing teeth are included in this
    plan." gives Yes. "not included" gives No. A blank description stays
    blank so the user fills it in.
    """
    description = str(description or "").strip()
    if not description:
        return ""
    if re.search(r"\bnot\s+included\b", description, re.IGNORECASE):
        return "No"
    return "Yes" if re.search(r"\bincluded\b", description, re.IGNORECASE) else "No"


def _dd_ins_waiting_periods_answer(text):
    """Answer for Waiting Periods from the "Waiting periods" section.

    As mapped by the BV team: "No waiting periods exist for the treatments
    ..." gives "Yes", any other section text gives "No". No section gives
    blank.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    for index, line in enumerate(lines):
        # OCR can add a short word to the heading, from a marker or icon beside it.
        if not re.fullmatch(
            r"waiting\s+periods?\s*:?(?:\s+[a-z0-9]{1,4})?", line, re.IGNORECASE
        ):
            continue
        section = []
        for value in lines[index + 1:index + 8]:
            if re.match(r"benefit\s+package\s+history\b|https?://", value, re.IGNORECASE):
                break
            if value:
                section.append(value)
        if not section:
            continue
        joined = " ".join(section)
        return "Yes" if re.search(r"no\s+waiting\s+periods?", joined, re.IGNORECASE) else "No"
    return ""


def _dd_ins_maximums_period(text):
    """Calendar or Fiscal Year from the "Calendar Individual Maximum" Type.

    That Type entry reads "Calendar Individual Maximum ... Accumulation
    period for this program (1/1/2026 - 12/31/2026)". The dates in the
    brackets become "01/01 - 12/31", the format the other PDF sources use.
    Only brackets before the next Type entry (Lifetime / Family Maximum) or
    the Deductibles section count.
    """
    compact = re.sub(r"\s+", " ", str(text or ""))
    section = re.search(
        r"\b(?:Calendar|Calender|Fiscal|Benefit|Contract|Plan)\s+Individual\s+Maximum\b"
        r"(.*?)(?=\b(?:Lifetime|Calendar|Calender|Fiscal)\s+(?:Individual|Family)\s+"
        r"(?:Maximum|Deductible)\b|\bDeductibles\b|$)",
        compact,
        re.IGNORECASE,
    )
    if not section:
        return ""
    period = re.search(
        r"\(\s*(\d{1,2})/(\d{1,2})/\d{2,4}\s*[-–]\s*(\d{1,2})/(\d{1,2})/\d{2,4}\s*\)",
        section.group(1),
    )
    if not period:
        return ""
    start_month, start_day, end_month, end_day = (int(part) for part in period.groups())
    return f"{start_month:02d}/{start_day:02d} - {end_month:02d}/{end_day:02d}"


_DD_INS_MONEY_COLUMNS = ("amount", "used", "remaining")


def _dd_ins_period_row_amount(text, row_kind, column="amount"):
    """Amount, Used or Remaining on a "Calendar <Individual|Family> <kind>" row.

    "Calendar Individual Maximum Diagnostic Delta Dental PPO Dentist
    $2,500.00 $109.00 $2,391.00" gives "$2,500.00" for Amount and
    "$2,391.00" for Remaining. row_kind is e.g. "Individual Maximum" or
    "Individual Deductible". A fiscal plan prints "Fiscal ..."; Lifetime
    (ortho) rows are not used.
    """
    compact = re.sub(r"\s+", " ", str(text or ""))
    kind = r"\s+".join(re.escape(part) for part in row_kind.split())
    # "Carryover" rows: plans whose accumulation period runs over two years.
    prefix = rf"\b(?:Calendar|Calender|Fiscal|Carryover|Benefit|Contract|Plan)\s+{kind}\b"
    match = re.search(
        rf"{prefix}[^$]{{0,200}}?({_MONEY_AMOUNT})\s+({_MONEY_AMOUNT})\s+({_MONEY_AMOUNT})",
        compact,
        re.IGNORECASE,
    )
    if match:
        return match.group(_DD_INS_MONEY_COLUMNS.index(column) + 1)
    if column != "amount":
        return ""
    # Amount alone when Used/Remaining are not printed on the row.
    match = re.search(rf"{prefix}[^$]{{0,200}}?({_MONEY_AMOUNT})", compact, re.IGNORECASE)
    return match.group(1) if match else ""


def _dd_ins_ortho_maximum_amount(text, column="amount"):
    """Amount, Used or Remaining on the Maximums row that lists Orthodontics
    as a Treatment type.

    "Lifetime Individual Maximum Orthodontics Delta Dental PPO Dentist
    $2,500.00 $0.00 $2,500.00" gives "$2,500.00" for Amount and Remaining.
    Orthodontics can be any entry of the Treatment type list ("Diagnostic",
    then "Orthodontics" on the next line, after the amounts). A Lifetime row
    is used before a Calendar one.
    """
    compact = re.sub(r"\s+", " ", str(text or ""))
    rows = re.finditer(
        r"\b(?:(Lifetime|Calendar|Calender|Fiscal|Carryover|Benefit|Contract|Plan)\s+)?"
        r"Individual\s+Maximum\b"
        r"(.*?)(?=\b(?:\w+\s+)?(?:Individual|Family)\s+(?:Maximum|Deductible)\b"
        r"|\bDeductibles\b|\bPlan\s+provisions\b|$)",
        compact,
        re.IGNORECASE,
    )
    found = []
    for row in rows:
        amounts = re.search(
            rf"({_MONEY_AMOUNT})\s+({_MONEY_AMOUNT})\s+({_MONEY_AMOUNT})", row.group(2)
        )
        if amounts and re.search(r"\bOrthodontics?\b", row.group(2), re.IGNORECASE):
            lifetime = (row.group(1) or "").lower() == "lifetime"
            found.append((not lifetime, amounts))
    if not found:
        return ""
    _rank, amounts = min(found, key=lambda item: item[0])
    return amounts.group(_DD_INS_MONEY_COLUMNS.index(column) + 1)


def _dd_ins_individual_maximum(text, column="amount"):
    """Amount/Used/Remaining on the "Calendar Individual Maximum" row."""
    return _dd_ins_period_row_amount(text, "Individual Maximum", column)


def _dd_ins_individual_deductible(text, column="amount"):
    """Amount/Used/Remaining on the "Calendar Individual Deductible" row."""
    return _dd_ins_period_row_amount(text, "Individual Deductible", column)


_DD_INS_TYPE_ROW_RE = re.compile(
    r"^(?:Calendar|Calender|Fiscal|Carryover|Lifetime|Benefit|Contract|Plan)\s+"
    r"(?:Individual|Family)\s+(?:Deductible|Maximum)\b",
    re.IGNORECASE,
)
_DD_INS_PRINT_ROW_RE = re.compile(
    r"\s*(https?://|\d{1,2}/\d{1,2}/\d{2,4},\s*\d{1,2}:\d{2})", re.IGNORECASE
)


def _dd_ins_treatment_types(page_word_lists, type_prefix):
    """Treatment type names listed for one Type row, joined with ", ".

    Maximums/Deductibles tables have columns Type | Treatment type | Network
    | Amount | Used | Remaining. One Type ("Calendar Family Deductible")
    lists many treatment types, one per line, and the list can continue on
    the next page (after the print header and a repeated column header).
    Reading stops at the next Type row or at text left of the Type column.
    """
    rows = []  # (top, words) across pages, tops shifted so pages stay in order
    offset = 0.0
    for words in page_word_lists or []:
        page_rows = _cluster_word_rows(words)
        for row in page_rows:
            top = offset + min(float(word.get("top", 0)) for word in row)
            rows.append((top, sorted(row, key=lambda w: float(w.get("x0", 0)))))
        if page_rows:
            offset += max(float(word.get("top", 0)) for word in words) + 8
    prefix_re = re.compile(
        r"^" + r"\s+".join(re.escape(part) for part in type_prefix.split()) + r"\b",
        re.IGNORECASE,
    )
    columns = None  # (type_x, treatment_x, network_x)
    names = []
    reading = False
    for _top, row in rows:
        tokens = [_word_token(word) for word in row]
        if {"type", "treatment", "network", "amount"} <= set(tokens):
            # Column header (repeated on each page of the table).
            columns = (
                float(row[tokens.index("type")].get("x0", 0)),
                float(row[tokens.index("treatment")].get("x0", 0)),
                float(row[tokens.index("network")].get("x0", 0)),
            )
            continue
        row_text = " ".join(str(word.get("text") or "") for word in row)
        if _DD_INS_PRINT_ROW_RE.match(row_text) or columns is None:
            continue
        type_x, treatment_x, network_x = columns
        type_text = " ".join(
            str(word.get("text") or "")
            for word in row
            if float(word.get("x0", 0)) < treatment_x - 5
        )
        if reading and (
            _DD_INS_TYPE_ROW_RE.match(type_text)
            or float(row[0].get("x0", 0)) < type_x - 4
        ):
            break
        if not reading:
            if not prefix_re.match(type_text):
                continue
            reading = True
        name = " ".join(
            str(word.get("text") or "")
            for word in row
            if treatment_x - 5 <= float(word.get("x0", 0)) < network_x - 5
        )
        name = _clean_extracted(name)
        if name:
            names.append(name)
    return ", ".join(names)


_DD_INS_PERCENT_RE = re.compile(r"^(\d{1,3}%(?:\s*[-–]\s*\d{1,3}%)?)")


def _dd_ins_overview_percent(text, treatment_type):
    """First Contract benefit level (PPO column) for a Benefits overview row.

        Treatment type   Contract benefit level
        Preventive
        100% 100% 100%           <- PPO, Premier, Non-Delta
        Routine Cleanings and Fluoride Treatment

    gives "100%" for "Preventive". A range prints as "50% - 80%". Rows are
    only read after a "Contract benefit level" header, and the percent line
    must follow the treatment type, so the same word in other tables
    (Maximums, Deductibles) is not used.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    name_re = re.compile(
        r"^" + r"\s+".join(re.escape(part) for part in treatment_type.split()) + r"\b",
        re.IGNORECASE,
    )
    in_table = False
    for index, line in enumerate(lines):
        if re.search(r"\bcontract\s+benefit\s+level\b", line, re.IGNORECASE):
            in_table = True
            continue
        if not in_table or not name_re.match(line):
            continue
        # OCR can put the percentages on the treatment type's own line
        # ("Restorative 50% - 80% 50% - 70% 50% - 70%").
        same_line = line[name_re.match(line).end():].strip()
        following = [value for value in lines[index + 1:index + 4] if value]
        candidates = ([same_line] if same_line else []) + following[:2]
        for value in candidates:
            value = _DD_INS_MARKER_RE.sub(" ", value).strip()
            match = _DD_INS_PERCENT_RE.match(value)
            if match:
                return re.sub(r"\s*[-–]\s*", " - ", match.group(1))
    return ""


_DD_INS_MARKER_RE = re.compile(r"(?:^|\s)F\d{1,3}(?=\s|$)")


def _dd_ins_benefits_overview_network(text):
    """First value under "Contract benefit level" in "Benefits overview".

        Treatment type   Contract benefit level
                         Delta Dental PPO Dentist   Delta Dental Premier Dentist ...

    gives "Delta Dental PPO Dentist". OCR can put the network columns on
    one line, or lift the taller "Non-Delta Dental Dentist (Benefits based
    on contract allowance)" header above the others. Non-Delta is always
    the last column, so the first other "... Dentist" name is used.
    """
    lines = [line.strip() for line in str(text or "").splitlines()]
    in_overview = False
    for index, line in enumerate(lines):
        if re.search(r"\bbenefits\s+overview\b", line, re.IGNORECASE):
            in_overview = True
            continue
        if not in_overview or not re.search(
            r"\bcontract\s+benefit\s+level\b", line, re.IGNORECASE
        ):
            continue
        names = []
        first_text = ""
        for value in lines[index + 1:index + 6]:
            value = _DD_INS_MARKER_RE.sub(" ", value).strip()
            if not value:
                continue
            if _DD_INS_PERCENT_RE.match(value):
                break
            first_text = first_text or value
            names.extend(
                name.strip()
                for name in re.findall(r".*?\bdentist\b", value, re.IGNORECASE)
            )
        for name in names:
            if not re.match(r"non[-\s]?delta\b", name, re.IGNORECASE):
                return _clean_extracted(name)
        if names:
            return _clean_extracted(names[0])
        if first_text:
            return _clean_extracted(first_text)
    return ""


# Screenshot pages to OCR: page 1 plus the first page of each Benefits search
# printout (4 more in the sample). About 0.6s each.
# Screenshot-only prints put Benefits search on page 20+; OCR every page.
_DD_INS_OCR_MAX_PAGES = 40

# Fields from the page 1 screenshot (member header and Benefits overview).
# _override_pms_subscriber_id: Member ID replaces the link Subscriber ID.
_DD_INS_HEADER_READERS = (
    ("_override_pms_subscriber_id", _dd_ins_member_id),
    ("group_name", _dd_ins_group_name),
    ("group_number", _dd_ins_group_number),
    ("effective_date_of_plan", _dd_ins_member_eligibility_start),
    ("provider_network_status", _dd_ins_benefits_overview_network),
)


_DD_TOOLKIT_OCR_MAX_PAGES = 20


def _dd_toolkit_member_alternate_id(text):
    """Subscriber ID from "Member Alternate ID: 938196684"."""
    match = re.search(
        r"\bMember\s+Alternate\s+ID\s*[:#]?\s*([A-Z0-9][A-Z0-9-]{3,})",
        str(text or ""),
        re.IGNORECASE,
    )
    return match.group(1) if match else ""


def _dd_toolkit_mailing_address(page_word_lists):
    """Address from the "Claims Mailing Address" block (right column).

        Claims Mailing Address
        Delta Dental                          <- skipped (first line)
        P.O. Box 9085
        Farmington Hills, MI 48333-9085
        Payer ID DDPMI, DDPIN, DDPOH

    becomes "P.O. Box 9085, Farmington Hills, MI 48333-9085". The block sits
    beside the Eligibility column, so only words at or right of the header
    are read. A trailing phone number and the Payer ID line are dropped
    (same line rules as DD INS).
    """
    for words in page_word_lists or []:
        # Rows come back in top order; sort each left to right.
        rows = [
            sorted(row, key=lambda word: float(word.get("x0", 0)))
            for row in _cluster_word_rows(words)
        ]
        for index, row in enumerate(rows):
            tokens = [_word_token(word) for word in row]
            for start in range(len(tokens) - 2):
                if tokens[start:start + 3] not in (
                    ["claims", "mailing", "address"],
                    ["claim", "mailing", "address"],
                ):
                    continue
                left = float(row[start].get("x0", 0)) - 5
                lines = []
                for below in rows[index + 1:index + 9]:
                    kept = [
                        str(word.get("text") or "")
                        for word in below
                        if float(word.get("x0", 0)) >= left
                    ]
                    if kept:
                        lines.append(" ".join(kept))
                address = _dd_ins_mailing_address(
                    "Claims Mailing Address\n" + "\n".join(lines)
                )
                if address:
                    return address
    return ""


def _dd_toolkit_label_value(page_word_lists, label):
    """Value after "<label>:" in the page 1 Eligibility column.

    The Claims Mailing Address column prints on the same rows ("Client
    Name: KUKA US Holdings Company LLC   Farmington Hills, MI ..."), so the
    value ends at the first wide gap between words.
    """
    label_tokens = [_word_token({"text": part}) for part in label.split()]
    count = len(label_tokens)
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            row = sorted(row, key=lambda word: float(word.get("x0", 0)))
            tokens = [_word_token(word) for word in row]
            for start in range(len(tokens) - count + 1):
                if tokens[start:start + count] != label_tokens:
                    continue
                if not str(row[start + count - 1].get("text") or "").endswith(":"):
                    continue
                kept = []
                for word in row[start + count:]:
                    if kept and float(word.get("x0", 0)) - float(kept[-1].get("x1", 0)) > 20:
                        break
                    kept.append(word)
                value = " ".join(str(word.get("text") or "") for word in kept).strip()
                if value:
                    return value
    return ""


def _dd_toolkit_eligible_since(value):
    """Date from "Yes as of 11/0 I /2022" (text layer splits and garbles it)."""
    match = re.search(r"\bas\s+of\s+(.+)$", str(value or ""), re.IGNORECASE)
    if not match:
        return ""
    compact = re.sub(r"\s+", "", match.group(1))
    compact = compact.translate(str.maketrans("IlO|o", "11011"))
    date = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})", compact)
    if not date:
        return ""
    month, day, year = date.groups()
    return f"{int(month):02d}/{int(day):02d}/{year}"


def _dd_toolkit_used_max(text, section_label, row_label="General", column="individual"):
    """(used, max) on a "<row_label> $ 50.00 / $ 50.00 $ 100.00/$ 150.00" row
    of the page 1 Maximum or Deductible table.

    section_label is "Maximum" or "Deductible" (the table's first header
    word). column is "individual" (first pair) or "family" (second pair,
    when printed). The text layer prints "/" as "I". Amounts come back as
    "$90.40" / "$1800.00".
    """
    text = str(text or "")
    money = r"\$\s*([\d,]+(?:\.\d{2})?)"
    pair = rf"{money}\s*[/I|l]\s*{money}"
    # The row is looked for only inside its own table (up to "applies to"),
    # so a row OCR dropped is not taken from the next table. A later copy of
    # the table (a second OCR pass) is tried next.
    for header in re.finditer(
        rf"\b{section_label}\s+Individual\s*\((?:used|met)\s*/\s*(?:max|ded)\)",
        text,
        re.IGNORECASE,
    ):
        table = text[header.end():]
        # "applies to" (OCR: "applics to").
        end = re.search(r"\bappl\w{1,3}\s+to\b", table, re.IGNORECASE)
        if end:
            table = table[:end.start()]
        row = re.search(
            # OCR can print "$" as "S$".
            rf"\b{re.escape(row_label)}\s+{pair}(?:[ \t]+S?{pair})?",
            table,
            re.IGNORECASE,
        )
        if not row:
            continue
        first = 3 if column == "family" else 1
        if not row.group(first):
            return "", ""
        return "$" + row.group(first), "$" + row.group(first + 1)
    return "", ""


def _dd_toolkit_deductible_applies_to(page_word_lists, table="deductible"):
    """"applies to" text of the Deductible (or Maximum) table's General /
    PPO Dentist row. table is "deductible" or "maximum".

        Deductible  Individual (met/ded)  Family (met/ded)
        General     $ 50.00 / $ 50.00     ...
                    applies to                                Benefit Periods
        PPO Dentist The Deductible does not apply to diagnostic and
        Premier ... emergency palliative treatment, ... sealants, and
        Nonpart...  General orthodontic services.             01/01/2026 to ...

    gives "The Deductible does not apply to diagnostic and preventive
    services, emergency palliative treatment, brush biopsy, X-rays,
    sealants, and orthodontic services." Words between the text column's
    left edge (just left of the "Individual" header) and the Benefit Periods
    column are read; network names, the "General" category and the period
    dates sit outside that band. Each sentence is one category's text; the
    one whose rows name "General" is returned (an "Orthodontic" text can
    print first), else the first.
    """
    for words in page_word_lists or []:
        rows = [
            sorted(row, key=lambda word: float(word.get("x0", 0)))
            for row in _cluster_word_rows(words)
        ]
        individual_left = None
        for index, row in enumerate(rows):
            tokens = [_word_token(word) for word in row]
            if tokens[:2] == [table, "individual"]:
                individual_left = float(row[1].get("x0", 0))
                continue
            if individual_left is not None and tokens[:2] in (
                ["maximum", "individual"], ["deductible", "individual"]
            ):
                # Next table starts before this one's "applies to".
                break
            in_table = individual_left is not None
            if not in_table or tokens[:2] != ["applies", "to"]:
                continue
            period = next(
                (word for word in row if _word_token(word) == "benefit"), None
            )
            right = float(period.get("x0", 0)) - 10 if period else 10000
            # Body text starts ~50pt left of the "Individual" header; the
            # network names and the "General" category print further left.
            left = individual_left - 60
            parts = []
            general = False
            first = ""
            for below in rows[index + 1:index + 20]:
                below_tokens = [_word_token(word) for word in below]
                if below_tokens[:2] in (
                    ["maximum", "individual"], ["deductible", "individual"]
                ):
                    break
                kept = [
                    str(word.get("text") or "")
                    for word in below
                    if left <= float(word.get("x0", 0)) < right
                    and not re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", str(word.get("text") or ""))
                ]
                if not kept:
                    if parts:
                        break
                    continue
                parts.extend(kept)
                general = general or any(
                    _word_token(word) == "general" and float(word.get("x0", 0)) < left
                    for word in below
                )
                if any(value.endswith(".") for value in kept):
                    # Drop anything after the sentence end on this row.
                    while parts and not parts[-1].endswith("."):
                        parts.pop()
                    sentence = re.sub(r"\s+", " ", " ".join(parts)).strip()
                    if general:
                        return sentence
                    first = first or sentence
                    parts = []
            return first or re.sub(r"\s+", " ", " ".join(parts)).strip()
    return ""


def _dd_toolkit_benefit_breakdown_text(text):
    """The Benefit Breakdown section (page 1 end to the Member Details
    printout), so the later Coverages search list is not read.
    """
    text = str(text or "")
    start = re.search(r"\bBenefit\s+Breakdown\b", text, re.IGNORECASE)
    if not start:
        return ""
    return _dd_toolkit_breakdown_until_end(text[start.end():])


# OCR can garble "Member Details" ("M e m be r Deta I Iso"), so the next
# printout sections end a Benefit Breakdown section too.
_DD_TOOLKIT_BREAKDOWN_END_RE = re.compile(
    r"\bMember\s+Details\b|\bAll\s+Family\s+Members\b|\bMember\s+Alternate\s+ID\b"
    r"|^Routine\s+Procedures\b|^Coverages\b|^Exclusions\s+And\s+Limitations\b",
    re.IGNORECASE | re.MULTILINE,
)
# Page header of every Benefit Breakdown printout page:
# "Patient Name: LEVI RUSSELL Client/Sub-Client#: 3644-0001 Relationship: ...".
_DD_TOOLKIT_BREAKDOWN_PAGE_HEADER_RE = re.compile(
    r"^Patient\s+Name:.*\bClient\s*/\s*Sub-?\s*Client", re.IGNORECASE | re.MULTILINE
)


def _dd_toolkit_breakdown_until_end(section):
    end = _DD_TOOLKIT_BREAKDOWN_END_RE.search(section)
    return section[:end.start()] if end else section


def _dd_toolkit_benefit_breakdown_blocks(text):
    """Every Benefit Breakdown section in text (a second OCR pass is
    appended as its own block), first one first.

    Printout pages 2+ do not repeat the "Benefit Breakdown" heading, and a
    print can place them after the Member Details pages. A page header
    ("Patient Name: ... Client/Sub-Client#") outside every headed section
    starts its own block.
    """
    text = str(text or "")
    found = []  # (start, end, block)
    for start in re.finditer(r"\bBenefit\s+Breakdown\b", text, re.IGNORECASE):
        block = _dd_toolkit_breakdown_until_end(text[start.end():])
        if block:
            found.append((start.start(), start.end() + len(block), block))
    for header in _DD_TOOLKIT_BREAKDOWN_PAGE_HEADER_RE.finditer(text):
        if any(begin <= header.start() < end for begin, end, _block in found):
            continue
        block = _dd_toolkit_breakdown_until_end(text[header.start():])
        if block:
            found.append((header.start(), header.start() + len(block), block))
    return [block for _begin, _end, block in sorted(found, key=lambda item: item[0])]


# Note bullet: "•", or what OCR reads it as ("*", "+", "¢", "«", "°", "e").
_DD_TOOLKIT_BULLET_RE = re.compile(r"^(?:[•*+¢«°·]\s*|e\s+(?=[A-Z]))")
_DD_TOOLKIT_PAGE_LINE_RE = re.compile(
    r"\bPage\s+\d+\s*$|^Patient\s+Name:", re.IGNORECASE
)
# Benefit Breakdown code row: "D3310 Root Canal 80% NIA", "D4381 Perio Not Covered NIA".
_DD_TOOLKIT_CODE_ROW_RE = re.compile(r"\d\s*%|\bnot\s+covered\b", re.IGNORECASE)


# Benefit Breakdown table headings, in printed order.
_DD_TOOLKIT_TABLE_HEADINGS = (
    "Diagnostic",
    "Preventive",
    "Bitewing Radiographs",
    "All Other Radiographs",
    "Brush Biopsy",
    "Sealants",
    "Minor Restorative",
    "Major Restorative",
    "Endodontics",
    "Periodontics",
    "Relines and Repairs",
    "Simple Extractions",
    "Other Oral Surgery",
    "TMD",
    "Other Basic Services",
    "Prosthodontics",
    "Implants",
    "Orthodontic Services",
)
def _dd_toolkit_heading_pattern(name):
    """Regex for a table heading with any spacing between its letters. The
    text layer can move a space into a word ("All OtherR adiographs",
    "MinorR estorative", "OrthodonticS ervices").
    """
    return r"\s*".join(re.escape(char) for char in name if not char.isspace())


_DD_TOOLKIT_TABLE_HEADING_RE = re.compile(
    r"^(?:%s)(?:\s+%%.*)?\s*$"
    % "|".join(_dd_toolkit_heading_pattern(name) for name in _DD_TOOLKIT_TABLE_HEADINGS),
    re.IGNORECASE,
)
_DD_TOOLKIT_ORTHO_HEADING = r"^" + _dd_toolkit_heading_pattern("Orthodontic Services") + r"\b"


def _dd_toolkit_block_notes(block, section):
    """Notes under one table heading in one Benefit Breakdown block."""
    lines = [line.strip() for line in block.splitlines()]
    # A heading may carry its column names: "Diagnostic % Waiting Period Met Date".
    heading = re.compile(
        rf"^{_dd_toolkit_heading_pattern(section)}(?:\s+%.*)?\s*$", re.IGNORECASE
    )
    for index, line in enumerate(lines):
        if not heading.match(line):
            continue
        notes = []
        for value in lines[index + 1:]:
            if (
                len(re.sub(r"[^A-Za-z0-9]", "", value)) < 3
                or _DD_TOOLKIT_PAGE_LINE_RE.search(value)
            ):
                # Table border noise ("I"), page footer, or the repeated
                # patient header between pages.
                continue
            bullet = _DD_TOOLKIT_BULLET_RE.match(value)
            if bullet:
                notes.append(value[bullet.end():].strip())
            elif notes and value[:1].islower():
                notes[-1] = f"{notes[-1]} {value}"
            elif notes or _DD_TOOLKIT_TABLE_HEADING_RE.match(value):
                # After the notes, or the next table heading when this
                # table has no notes.
                break
            # Otherwise a code row, or a row OCR garbled: keep looking.
        return notes
    return []


def _dd_toolkit_section_notes(text, section):
    """Bullet notes ("• ...") under a Benefit Breakdown table heading.

    Notes follow the code rows; a wrapped note continues on a line starting
    in lower case. Reading stops at the first other line after the notes,
    or at the next table heading. When the first Benefit Breakdown block has
    none, a later block (second OCR pass) is tried.
    """
    for block in _dd_toolkit_benefit_breakdown_blocks(text):
        notes = _dd_toolkit_block_notes(block, section)
        if notes:
            return notes
    return []


def _dd_toolkit_missing_tooth_clause(text):
    """Last Prosthodontics note: "Payment will be made ..." (teeth missing
    before coverage are paid) gives "No MTC", anything else "MTC".
    """
    notes = _dd_toolkit_section_notes(text, "Prosthodontics")
    if not notes:
        return ""
    # Usually the last note, but a plan can print it first.
    if any(
        re.search(r"\bpayment\s+will\s+be\s+made\b", note, re.IGNORECASE) for note in notes
    ):
        return "No MTC"
    return "MTC"


def _dd_toolkit_table_met_date(text, table="Diagnostic"):
    """Waiting Period Met Date of a Benefit Breakdown table's first code row.

        Diagnostic % Waiting Period Met Date
        ]D0120 I Oral Exam 100% I NIA

    gives "N/A" (the text layer prints N/A as "NIA" / "N1A"). A date in that
    column is returned as printed. With a column pair per network the heading
    wraps ("Waiting Period" above "Diagnostic % Met Date % Met Date"); the
    first pair is read, the one the "%" fields use.
    """
    header = re.compile(
        rf"^\s*{re.escape(table)}\s+%\s+(?:Waiting\s+Period\s+)?Met\s+Date\b", re.IGNORECASE
    )
    lines = _dd_toolkit_breakdown_with(text, header.pattern).splitlines()
    for index, line in enumerate(lines):
        if not header.match(line):
            continue
        for row in lines[index + 1:index + 6]:
            percent = re.search(r"\d{1,3}\s*%|Not\s+Covered", row, re.IGNORECASE)
            if not percent:
                continue
            rest = row[percent.end():]
            following = re.search(r"\d{1,3}\s*%|Not\s+Covered", rest, re.IGNORECASE)
            if following:
                rest = rest[:following.start()]
            rest = rest.strip(" |I")
            date = re.search(r"\d{1,2}/\d{1,2}/\d{2,4}", rest)
            if date:
                return date.group(0)
            if re.match(r"N\s*[/I1l|]\s*A\b", rest, re.IGNORECASE):
                return "N/A"
            return rest
        return ""
    return ""


def _dd_toolkit_fmx_pano_shared(notes):
    """"Yes" when one note limits FMX and Pano together ("Full mouth x-rays
    ... or a panorex are payable once in any three year period"), else "No".
    """
    if not notes:
        return ""
    fmx = r"(?:full\s+mouth|\bfmx\b|complete\s+series|\bD0210\b)"
    pano = r"(?:panor|\bpano\b|\bD0330\b)"
    for note in notes:
        if re.search(fmx, note, re.IGNORECASE) and re.search(pano, note, re.IGNORECASE):
            return "Yes"
    return "No"


def _dd_toolkit_pa_limitation(notes):
    """Notes that mention PAs (periapical / PA / D0220); none -> "No Frequency"."""
    pa_notes = [
        note
        for note in notes or []
        if re.search(r"periapical|\bPAs?\b|\bD0220\b", note, re.IGNORECASE)
    ]
    return " ".join(pa_notes) if pa_notes else "No Frequency"


def _dd_toolkit_note_age_limit(note):
    """Age from a note: "for age 18 and under" / "through age 18" / "up to
    age 18" give "18"; "under age 19" gives "18". The note itself when it
    names no age.
    """
    note = str(note or "")
    below = re.search(r"\b(?:under|below|younger\s+than)\s+(?:the\s+)?age\s+(?:of\s+)?(\d{1,2})\b", note, re.IGNORECASE)
    if below:
        return str(int(below.group(1)) - 1)
    age = re.search(r"\bage\s+(?:of\s+)?(\d{1,2})\b", note, re.IGNORECASE)
    if age:
        return age.group(1)
    return note.strip()


def _dd_toolkit_note_ages(note):
    """Every age limit in a note, in order: "first permanent molars for age 8
    and under; second permanent molars for age 13 and under" gives "8 / 13".
    One age gives just that age; "" when the note names none.
    """
    ages = []
    for part in re.split(r"[;.]\s*", str(note or "")):
        if not re.search(r"\bage\b", part, re.IGNORECASE):
            continue
        age = _dd_toolkit_note_age_limit(part)
        if age.isdigit() and age not in ages:
            ages.append(age)
    return " / ".join(ages)


def _dd_toolkit_perm_molars(note):
    """The permanent molars part of a note, with its ages: "Sealants are
    payable for the first permanent molars for age 8 and under; second
    permanent molars for age 13 and under. Limited to once ..." gives "first
    permanent molars for age 8 and under; second permanent molars for age 13
    and under". "" when the note names none.
    """
    which = r"(?:first|1st|second|2nd|third|3rd)"
    match = re.search(
        rf"\b(?:{which}(?:\s+(?:and|or)\s+{which})?\s+)?permanent\s+molars?\b"
        r".*?(?=[\s,;]*\b(?:limited\s+to|payable|once|twice|only)\b|\.|$)",
        str(note or ""),
        re.IGNORECASE,
    )
    return match.group(0).strip(" ,;") if match else ""


def _dd_toolkit_without_age(note):
    """A note without its age limit, which has a field of its own: "payable
    twice per calendar year for age 18 and under." gives "payable twice per
    calendar year."."""
    return re.sub(
        r",?\s*\b(?:(?:for|through|up\s+to|to|until)\s+)?(?:(?:under|below)\s+)?(?:the\s+)?"
        r"age\s+(?:of\s+)?\d{1,2}(?:\s+(?:and|or)\s+(?:under|younger|below))?\b",
        "", str(note or ""), flags=re.IGNORECASE,
    ).strip()


def _dd_toolkit_crowns_downgrade(text, percent, notes):
    """"Yes" when the D2740 row says "Optional" or a Major Restorative note
    about crowns mentions a downgrade / alternate benefit; "No" when the row
    has a percentage or is not covered; "" when the row was not found.
    """
    optional = _dd_toolkit_code_optional(text, "D2740")
    downgrade = re.compile(r"\bdowngrad|\balternat|\boption(?:al|ed)\b", re.IGNORECASE)
    if optional or (percent and any(
        re.search(r"\bcrowns?\b", note, re.IGNORECASE) and downgrade.search(note)
        for note in notes or []
    )):
        return "Yes"
    return "No" if percent else ""


def _dd_toolkit_history_value(value):
    """Office Visit answer without its leading "No": "No Payment was issued
    on service date of 06/13/2026" gives "Payment was issued on ..."."""
    return re.sub(r"^No\b[\s,.:-]*", "", str(value or "").strip(), flags=re.IGNORECASE)


def _dd_toolkit_routine_dates(page_word_lists, text):
    """Label -> service dates from the Routine Procedures tables:

        Procedures        Eligible   Service Dates
        Full Mouth X-rays Yes        05/18/2026

    gives {"full mouth x-rays": ["05/18/2026"]}. A page that names another
    patient (a family member's screenshot in the same PDF) is skipped.
    """
    def name_tokens(value):
        return re.findall(r"[a-z]+", value.lower())

    patient = re.search(r"Patient Name:\s*(.+?)\s+Client/Sub", text, re.IGNORECASE)
    patient = name_tokens(patient.group(1)) if patient else []
    dates = {}
    for words in page_word_lists or []:
        lines = [
            " ".join(str(w["text"]) for w in sorted(row, key=lambda w: float(w["x0"])))
            for row in _cluster_word_rows(words)
        ]
        named = next(
            (m.group(1) for m in (re.search(r"Patient Name:\s*(.+)", line, re.IGNORECASE)
                                  for line in lines) if m),
            "",
        )
        if patient and named and not {patient[0], patient[-1]} <= set(name_tokens(named)):
            continue
        in_table = False
        for line in lines:
            if re.match(r"Procedures\s+Eligible\b", line, re.IGNORECASE):
                in_table = True
            elif re.match(r"Coverages\b", line, re.IGNORECASE):
                in_table = False
            row = re.match(r"(.+?)\s+(?:Yes|No)\b(.*)$", line, re.IGNORECASE)
            if in_table and row:
                found = re.findall(r"\d{1,2}/\d{1,2}/\d{4}", row.group(2))
                if found:
                    dates.setdefault(row.group(1).strip().lower(), found)
    return dates


def _dd_toolkit_history(answer, routine_dates):
    """History of a service: the Office Visit answer when it has a service
    date, else the Routine Procedures dates, else "No History". "" when the
    PDF does not list the service at all."""
    value = _dd_toolkit_history_value(answer)
    if re.search(r"\d{1,2}/\d{1,2}/\d{2,4}", value):
        return value
    if routine_dates:
        return "Service date%s of %s" % (
            "s" if len(routine_dates) > 1 else "", ", ".join(routine_dates)
        )
    return "No History" if value or answer else ""


def _dd_toolkit_no_deductible(text):
    """Whether the plan prints "There is no deductible for this contract"."""
    return bool(re.search(r"\bthere\s+is\s+no\s+deductible\b", text or "", re.IGNORECASE))


def _dd_toolkit_ortho_deductible(text, applies_to):
    """"No Ded" when the plan has no deductible, or its Deductible "applies
    to" text does not name ortho or says it does not apply to it. "Ded Apply
    to Ortho" when the text says it does; "No Info" when a text was not found.
    """
    if _dd_toolkit_no_deductible(text):
        return "No Ded"
    if not applies_to:
        return "No Info"
    if re.search(r"\bortho", applies_to, re.IGNORECASE) and not re.search(
        r"\bnot\s+apply\b|\bexcept\b|\bexcluding\b", applies_to, re.IGNORECASE
    ):
        return "Ded Apply to Ortho"
    return "No Ded"


def _dd_toolkit_filling_notes(notes):
    """Minor Restorative notes about fillings: not the ones about veneers or
    inlays, which print in the same table."""
    return [
        note for note in notes or []
        if not re.search(r"\b(?:veneers?|laminate|inlays?)\b", note, re.IGNORECASE)
    ]


def _dd_toolkit_crown_limitation(notes):
    """The Major Restorative note that gives the crown frequency ("Cast
    restorations (including crowns and onlays) ... once in any seven-year
    period"), wherever it prints in the list; else "No Frequency"."""
    return next(
        (note for note in notes or []
         if re.search(r"\bcrowns?\b|\bcast\s+restorations?\b", note, re.IGNORECASE)
         and _dd_toolkit_notes_frequency([note]) != "No Frequency"),
        "No Frequency",
    )


def _dd_toolkit_frequency_clause(note):
    """Frequency part of a note: "Sealants are payable for ... age 13 and
    under; limited to once per tooth per three-year period." gives "once per
    tooth per three-year period". The whole note when no part reads as a
    frequency.
    """
    note = str(note or "").strip()
    count = r"(?:once|twice|one|two|three|four|\d+)(?:\s+times?)?"
    for part in re.split(r"[;.]\s*", note):
        match = re.search(
            rf"\b{count}\s+(?:per|in|every|within)\b.*", part, re.IGNORECASE
        )
        if match:
            return match.group(0).strip(" ,;.")
    return note


def _dd_toolkit_notes_frequency(notes):
    """Frequency clause from the first note that has one, or "No Frequency".

    "Posterior composite resin restorations are covered services." has no
    frequency, so a table with only that note gives "No Frequency".
    """
    for note in notes or []:
        clause = _dd_toolkit_frequency_clause(note)
        if clause and clause != str(note or "").strip():
            return clause
    return "No Frequency"


def _dd_toolkit_coverage_code_value(text, code):
    """Value after a code in the Coverages procedure code search results.

        Medical Surgical Procedures
        80
        D7953
        Not Covered

    gives "Not Covered"; a number gives "N%".
    """
    start = re.search(r"^Coverages\b", text, re.IGNORECASE | re.MULTILINE)
    if not start:
        return ""
    code_line = re.compile(
        rf"^[\[\]|IJ\s]*{_dd_ins_code_token_re(code).pattern}[\s|I]*$", re.IGNORECASE
    )
    lines = [line.strip() for line in text[start.end():].splitlines()]
    for index, line in enumerate(lines):
        if not code_line.match(line):
            continue
        for value in lines[index + 1:index + 4]:
            if re.match(r"^not\s+covered\b", value, re.IGNORECASE):
                return "Not Covered"
            number = re.match(r"^(\d{1,3})\s*%?$", value)
            if number and int(number.group(1)) <= 100:
                return f"{number.group(1)}%"
        return ""
    return ""


def _dd_toolkit_arestin_limitation(notes):
    """Frequency from a Periodontics note about D4381 (Arestin / localized
    antimicrobial delivery); "No info on web" when no note covers it.
    """
    for note in notes or []:
        if re.search(r"\bD4381\b|\barestin\b|\bantimicrobial\b", note, re.IGNORECASE):
            return _dd_toolkit_frequency_clause(note)
    return "No info on web"


def _dd_toolkit_breakdown_with(text, pattern):
    """First Benefit Breakdown block where pattern matches (multiline,
    case-insensitive); "" when none does. Later printout pages can be their
    own block, so a table is not always in the first one.
    """
    for block in _dd_toolkit_benefit_breakdown_blocks(text):
        if re.search(pattern, block, re.IGNORECASE | re.MULTILINE):
            return block
    return ""


def _dd_toolkit_ortho_line(text, prefix):
    """Line starting with prefix below the Orthodontic Services table (these
    lines are not bullets), joined with its wrapped lower-case continuation
    lines. None when there is no Orthodontic Services heading; "" when no
    line starts with prefix.
    """
    breakdown = _dd_toolkit_breakdown_with(text, _DD_TOOLKIT_ORTHO_HEADING)
    heading = re.search(_DD_TOOLKIT_ORTHO_HEADING, breakdown, re.IGNORECASE | re.MULTILINE)
    if not heading:
        return None
    lines = [line.strip() for line in breakdown[heading.end():].splitlines()]
    for index, line in enumerate(lines):
        if not re.match(prefix, line, re.IGNORECASE):
            continue
        value = line
        for following in lines[index + 1:]:
            if not following[:1].islower() or _DD_TOOLKIT_PAGE_LINE_RE.search(following):
                break
            value = f"{value} {following}"
        return value
    return ""


def _dd_toolkit_paid_at_prep_or_seat(text):
    """"Delta Dental pays for crowns, ... based on the seat/delivery date of
    the permanent appliance." below the Orthodontic Services table.
    """
    return _dd_toolkit_ortho_line(text, r"^Delta\s+Dental\s+pays\b") or ""


def _dd_toolkit_quads_per_day(text):
    """Sentence about quads / quadrants in the text below the Orthodontic
    Services table; "No info on web" when none mentions quads, "" when there
    is no Orthodontic Services table.
    """
    breakdown = _dd_toolkit_breakdown_with(text, _DD_TOOLKIT_ORTHO_HEADING)
    heading = re.search(_DD_TOOLKIT_ORTHO_HEADING, breakdown, re.IGNORECASE | re.MULTILINE)
    if not heading:
        return ""
    lines = [
        line.strip()
        for line in breakdown[heading.end():].splitlines()
        if line.strip() and not _DD_TOOLKIT_PAGE_LINE_RE.search(line)
    ]
    for sentence in re.split(r"(?<=\.)\s+", " ".join(lines)):
        if re.search(r"\bquad(?:rant)?s?\b", sentence, re.IGNORECASE):
            return sentence.strip()
    return "No info on web"


def _dd_toolkit_ortho_max_age(text, name="IRS"):
    """"Max Age" for a row of the Ortho Information age limit table:

        Name Max Age Min Age Rule
        IRS 19 0 Birth Day

    gives "19" for IRS.
    """
    section = re.search(r"^Ortho\s+Information\b", text, re.IGNORECASE | re.MULTILINE)
    if not section:
        return ""
    header = re.compile(r"^Name\s+Max\s+Age\b", re.IGNORECASE | re.MULTILINE)
    header_match = header.search(text, section.end())
    if not header_match:
        return ""
    for line in text[header_match.end():].splitlines()[1:12]:
        row = re.match(rf"^\s*{re.escape(name)}\s+(\d{{1,3}})\b", line, re.IGNORECASE)
        if row:
            return row.group(1)
    return ""


def _dd_toolkit_office_visit(page_word_lists):
    """Label -> "Yes/No message" from the two-column Office Visit table:

        Exam             Yes                        Bitewings  No  Payment was issued on
        Adult Cleaning   No  Payment was issued                     service date of05/18/2026
                             on service dates of
                             12/05/2026,05/18/2026

    gives {"exam": "Yes", "bitewings": "No Payment was issued on service date
    of 05/18/2026", "adult cleaning": "No Payment was issued on service dates
    of 12/05/2026, 05/18/2026", ...}. Columns split halfway between the two
    Yes/No columns; a label row is one with a Yes/No word after the label.
    """
    for words in page_word_lists or []:
        rows = [sorted(row, key=lambda w: w["x0"]) for row in _cluster_word_rows(words)]
        start = None
        for index, row in enumerate(rows):
            tokens = [_word_token(w) for w in row]
            if "office" in tokens and "visit" in tokens:
                start = index + 1
                break
        if start is None:
            continue
        body = []
        for row in rows[start:]:
            tokens = [_word_token(w) for w in row]
            if "benefit" in tokens and "breakdown" in tokens:
                break
            body.append(row)
        answer_x = sorted(
            w["x0"] for row in body for w in row if _word_token(w) in ("yes", "no")
        )
        if not answer_x:
            continue
        # Split between the left and right Yes/No columns.
        left, right = answer_x[0], answer_x[-1]
        split = (left + right) / 2 if right - left > 100 else 10 ** 6
        entries = {}
        for side in (0, 1):
            current = None
            for row in body:
                part = [w for w in row if (w["x0"] >= split) == bool(side)]
                if not part:
                    continue
                answer = next(
                    (i for i, w in enumerate(part)
                     if i > 0 and _word_token(w) in ("yes", "no")),
                    None,
                )
                if answer is not None:
                    current = " ".join(w["text"] for w in part[:answer]).lower()
                    entries[current] = [w["text"] for w in part[answer:]]
                elif current:
                    entries[current].extend(w["text"] for w in part)
        result = {}
        for label, values in entries.items():
            value = " ".join(values)
            value = re.sub(r"\bof(?=\d)", "of ", value)
            value = re.sub(r",(?=\d)", ", ", value)
            result[label] = value
        return result
    return {}


def _dd_toolkit_network(text):
    """"Network:" value above Routine Procedures, e.g. "Network: Premier
    Dentist Birthdate: 01/23/1970" gives "Premier Dentist".
    """
    match = re.search(
        r"\bNetwork\s*:\s*(.+?)(?=\s+(?:Birth\s*date|Relationship|Eligibility)\b|[-—–]{2,}|$)",
        text,
        re.IGNORECASE | re.MULTILINE,
    )
    return match.group(1).strip(" -—–,") if match else ""


def _dd_toolkit_prophylaxis_note(notes):
    """(kind, note) for the Preventive note starting "Prophylaxes": kind is
    "periodontal" when it also says periodontal, "additional" when it says
    additional, else "" (no such note, or neither word).
    """
    for note in notes or []:
        if not re.match(r"^Prophylax[ie]s\b", note, re.IGNORECASE):
            continue
        if re.search(r"\bperiod[eo]ntal\b", note, re.IGNORECASE):
            return "periodontal", note
        if re.search(r"\badditional\b", note, re.IGNORECASE):
            return "additional", note
    return "", ""


def _dd_toolkit_perio_maint_limitation(notes):
    """Perio Maintenance (D4910) Limitations from the "Prophylaxes" note:
    its frequency when it says periodontal, "No Frequency" when it says
    additional, else "No info on web".
    """
    kind, note = _dd_toolkit_prophylaxis_note(notes)
    if kind == "periodontal":
        return _dd_toolkit_notes_frequency([note])
    if kind == "additional":
        return "No Frequency"
    return "No info on web"


def _dd_toolkit_d4910_combined(notes):
    """From the Preventive note starting "Prophylaxes": "Yes" when it also
    says periodontal (cleanings shared with perio maintenance), "No" when it
    says additional, else "No info on web".
    """
    kind, _note = _dd_toolkit_prophylaxis_note(notes)
    return {"periodontal": "Yes", "additional": "No"}.get(kind, "No info on web")


def _dd_toolkit_breakdown_page_indexes(ocr_pages):
    """OCR'd page indexes from the one with "Benefit Breakdown" up to the
    member details printout (Member Alternate ID / Routine Procedures), plus
    later printout pages ("Patient Name: ... Client/Sub-Client#" header) that
    a print places after the member details pages.
    """
    indexes = []
    started = False
    in_run = False
    for index in sorted(ocr_pages or {}):
        page_text = " ".join(str(w.get("text", "")) for w in ocr_pages[index])
        member_details = re.search(
            r"\bAlternate\s+ID\b|\bRoutine\s+Procedures\b", page_text, re.IGNORECASE
        )
        if not started and re.search(r"\bBenefit\s+Breakdown\b", page_text, re.IGNORECASE):
            started = in_run = True
            indexes.append(index)
            continue
        if not started:
            continue
        if in_run and member_details:
            in_run = False
        if in_run:
            indexes.append(index)
        elif re.search(r"\bClient\s*/\s*Sub-?\s*Client", page_text, re.IGNORECASE) and not (
            re.search(r"\bAlternate\s+ID\b", page_text, re.IGNORECASE)
        ):
            indexes.append(index)
    return set(indexes)


def _dd_toolkit_code_rows(text, code):
    """Benefit Breakdown rows of a code, each as the text after the code.

    "DlllO Cleaning 100% NIA" gives " Cleaning 100% NIA" for D1110. The
    text layer garbles
    codes (1 -> l/I, 0 -> O) and sometimes prints table borders before them
    ("[D1351 I Sealant", "]D0120 I Oral Exam", "I D7140 I Extraction").
    """
    # Lookalikes from the text layer and OCR: 0 -> O/o, 1 -> I/l/L/i/|/]/!,
    # 5 -> S, 8 -> B. The D can be read as 0/O/b, get an extra S/O after it
    # ("DS5110", "DO0350"), or be dropped ("0120 Oral Exam"). A table border
    # can print before the code ("[D1351", "]D0120", "I D7140", "1D2740",
    # "'D2140").
    lookalike = {
        "0": "[0Oo]",
        "1": r"[1IlLi|\]!]",
        "5": "[5S]",
        "8": "[8B]",
    }
    code = str(code or "").strip().upper()
    digits = "".join(lookalike.get(char, re.escape(char)) for char in code[1:])
    code_pattern = (
        rf"^\s*(?:[\[\]|IJ1'‘’]\s*)?(?:[D0Ob][SO]?)?{digits}(?![0-9A-Za-z])"
    )
    code_re = re.compile(code_pattern)
    lines = [
        line for block in _dd_toolkit_benefit_breakdown_blocks(text)
        for line in block.splitlines()
    ]
    matches = [(line, code_re.match(line)) for line in lines]
    return [line[match.end():] for line, match in matches if match]


def _dd_toolkit_code_percent(text, code):
    """"%" column for a code row in Benefit Breakdown: "100%", or "Not
    Covered" for "D4381 Perio Not Covered NIA"."""
    for row in _dd_toolkit_code_rows(text, code):
        percent = re.search(r"\b(\d{1,3})\s*%", row)
        if percent and int(percent.group(1)) <= 100:
            return f"{int(percent.group(1))}%"
        if re.search(r"\bnot\s+covered\b", row, re.IGNORECASE):
            return "Not Covered"
    return ""


def _dd_toolkit_code_optional(text, code):
    """Whether the code's "%" column says "Optional" (an allowance for the
    customary service is paid): "D2391 Resin Optional N/A"."""
    return any(
        re.search(r"\boptional\b", row, re.IGNORECASE)
        for row in _dd_toolkit_code_rows(text, code)
    )


def _dd_toolkit_remaining(used, maximum):
    """maximum - used as "$1709.60" (never below $0.00); "" if either is
    missing. Same no-comma style as the printed amounts.
    """
    def amount(value):
        cleaned = str(value or "").replace("$", "").replace(",", "").strip()
        try:
            return Decimal(cleaned)
        except (InvalidOperation, ValueError):
            return None

    used_value, max_value = amount(used), amount(maximum)
    if used_value is None or max_value is None:
        return ""
    remaining = max(max_value - used_value, Decimal("0"))
    return "$" + format(remaining.quantize(Decimal("0.01")), "f")


def _dd_toolkit_benefit_period(text):
    """Calendar or Fiscal Year from the Maximum and Deductibles section's
    Benefit Periods column: "01/01/2026 to 12/31/2026" gives
    "01/01 - 12/31" (the format the other PDF sources use). The first
    dated period after the "Benefit Periods" header is the General row.
    """
    text = str(text or "")
    section = re.search(r"\bMaximums?\s+and\s+Deductibles?\b", text, re.IGNORECASE)
    if section:
        text = text[section.end():]
    header = re.search(r"\bBenefit\s+Periods?\b", text, re.IGNORECASE)
    if not header:
        return ""
    period = re.search(
        r"\b(\d{1,2})/(\d{1,2})/\d{4}\s*(?:to|-|–)\s*(\d{1,2})/(\d{1,2})/\d{4}\b",
        text[header.end():],
        re.IGNORECASE,
    )
    if not period:
        return ""
    start_month, start_day, end_month, end_day = (int(part) for part in period.groups())
    return f"{start_month:02d}/{start_day:02d} - {end_month:02d}/{end_day:02d}"


def _dd_toolkit_cob_payment_option(text):
    """Coordination of Benefits from "Payment Option Type: Standard" in the
    COB Information section. The value ends at the line end or the next
    "Key:" printed beside it.
    """
    text = str(text or "")
    section = re.search(r"\bCOB\s+Information\b", text, re.IGNORECASE)
    if section:
        text = text[section.end():]
    match = re.search(
        r"\bPayment\s+Option\s+Type\s*:\s*([^\n]+)", text, re.IGNORECASE
    )
    if not match:
        return ""
    value = re.split(r"\s+[A-Z][A-Za-z ]{1,30}:", match.group(1))[0]
    return value.strip(" .,;")


def _dd_toolkit_payor_id(text):
    """Payer ID from "Payor ID: DDPMI" in the Client Benefit Information
    section. The page 1 "Payer ID DDPMI, DDPIN, DDPOH" list is not used.
    """
    text = str(text or "")
    section = re.search(r"\bClient\s+Benefit\s+Information\b", text, re.IGNORECASE)
    if section:
        text = text[section.end():]
    match = re.search(r"\bPayor\s+ID\s*[:#]?\s*([A-Z0-9]{2,})\b", text, re.IGNORECASE)
    return match.group(1) if match else ""


def _dd_toolkit_insurance_company(text):
    """Insurance company from the "Be sure to visit us at <link>" line.

    The Delta Dental site names the company: "www.deltadentalmi.com" or
    "http://www.deltadentalmi.com/" gives "DD of MI";
    "deltadentalofnj.com" gives "DD of NJ". Any other link is kept as
    printed.
    """
    match = re.search(
        r"\bvisit\s+us\s+at\s+((?:https?://)?(?:www\.)?[A-Za-z0-9.-]+\.[A-Za-z]{2,}/?)",
        str(text or ""),
        re.IGNORECASE,
    )
    if not match:
        return ""
    link = match.group(1)
    site = re.match(
        r"(?:https?://)?(?:www\.)?deltadental(?:of)?([a-z]+)\.(?:com|org|net)/?$",
        link,
        re.IGNORECASE,
    )
    if site:
        return "DD of " + site.group(1).upper()
    return link.rstrip("/")


def extract_dd_toolkit_fields_from_pdf_bytes(pdf_bytes):
    """Fields read from a DD ToolKit PDF. Field mappings are added per field.

    Only DD ToolKit mappings fill fields here; DD INS readers are not used as
    a fallback. Image-only pages are read with OCR (--psm 6, as DD INS).
    """
    text, _words, page_word_lists = _read_pdf_text_and_words(pdf_bytes)
    found = {"_plan_notes": []}
    # Screenshot pages can carry a few text words (the "DELTA DENTAL" logo).
    # Table borders are whitened first so bordered code rows OCR cleanly.
    ocr_text, ocr_pages = _ocr_image_only_pages_words(
        pdf_bytes, page_word_lists, _DD_TOOLKIT_OCR_MAX_PAGES, config="--psm 6",
        max_text_words=5, preprocess=_ocr_without_table_lines,
    )
    # Text pages plus OCR'd screenshot pages, in page order, for layout readers.
    layout_pages = [
        ocr_pages.get(index, words) for index, words in enumerate(page_word_lists)
    ]
    if ocr_text:
        text = ocr_text + "\n" + text
    # Shaded code rows OCR badly at 300 dpi; a 200 dpi pass of the Benefit
    # Breakdown pages reads them. Appended last so code lookups fall back to
    # it and every other reader keeps the first pass.
    breakdown_pages = _dd_toolkit_breakdown_page_indexes(ocr_pages)
    if breakdown_pages:
        second_text, _second_pages = _ocr_image_only_pages_words(
            pdf_bytes, page_word_lists, len(breakdown_pages), config="--psm 6",
            max_text_words=5, resolution=200, only_pages=breakdown_pages,
        )
        if second_text:
            text = text + "\n" + second_text
    network = _dd_toolkit_network(text)
    if network:
        found["provider_network_status"] = network
    # Member Alternate ID replaces the link Subscriber ID.
    member_id = _dd_toolkit_member_alternate_id(text)
    if member_id:
        found["_override_pms_subscriber_id"] = member_id
    company = _dd_toolkit_insurance_company(text)
    if company:
        found["insurance_company_phone"] = company
    group_name = _dd_toolkit_label_value(layout_pages, "Client Name")
    if group_name:
        found["group_name"] = group_name
    group_number = _dd_toolkit_label_value(layout_pages, "Client Number")
    if group_number:
        found["group_number"] = group_number
    effective = _dd_toolkit_eligible_since(
        _dd_toolkit_label_value(layout_pages, "Currently Eligible")
    )
    if effective:
        found["effective_date_of_plan"] = effective
    benefit_year = _dd_toolkit_benefit_period(text)
    if benefit_year:
        found["calendar_or_fiscal_year"] = benefit_year
    # Maximum table, General row, Individual (used/max): Annual Max Amount is
    # the value after "/"; Annual Max Remaining is max minus used.
    max_used, annual_max = _dd_toolkit_used_max(text, "Maximum")
    if annual_max:
        found["annual_max_amount"] = annual_max
    max_remaining = _dd_toolkit_remaining(max_used, annual_max)
    if max_remaining:
        found["annual_max_remaining"] = max_remaining
    # Ortho Lifetime Max: the "Orthodontic" row, value after "/"; Ortho LTM
    # Remaining is max minus used.
    ortho_used, ortho_max = _dd_toolkit_used_max(text, "Maximum", row_label="Orthodontic")
    if ortho_max:
        found["ortho_lifetime_max"] = ortho_max
    ortho_remaining = _dd_toolkit_remaining(ortho_used, ortho_max)
    if ortho_remaining:
        found["ortho_ltm_remaining"] = ortho_remaining
    # Deductible table, General row, Individual (met/ded): Individual
    # Deductible is the value after "/"; Remaining is deductible minus met.
    deductible_met, deductible = _dd_toolkit_used_max(text, "Deductible")
    if deductible:
        found["individual_deductible"] = deductible
    deductible_remaining = _dd_toolkit_remaining(deductible_met, deductible)
    if deductible_remaining:
        found["individual_deductible_met"] = deductible_remaining
    # Same row, Family (met/ded) column.
    family_met, family_deductible = _dd_toolkit_used_max(
        text, "Deductible", column="family"
    )
    if family_deductible:
        found["family_deductible"] = family_deductible
    family_remaining = _dd_toolkit_remaining(family_met, family_deductible)
    if family_remaining:
        found["family_deductible_met"] = family_remaining
    deductible_applies = _dd_toolkit_deductible_applies_to(layout_pages)
    if deductible_applies:
        found["deductible_applies_to"] = deductible_applies
    if _dd_toolkit_no_deductible(text) and not deductible:
        for key in (
            "individual_deductible", "individual_deductible_met",
            "family_deductible", "family_deductible_met", "deductible_applies_to",
        ):
            found[key] = "No Ded"
    found["ortho_deductible"] = _dd_toolkit_ortho_deductible(text, deductible_applies)
    # Maximum table's "applies to" text, kept as printed.
    max_applies = _dd_toolkit_deductible_applies_to(layout_pages, "maximum")
    if max_applies:
        found["preventative_subject_to_annual_max"] = max_applies
    # Benefit Breakdown "%" column per code.
    preventative = _dd_toolkit_code_percent(text, "D1110")
    if preventative:
        found["preventative"] = preventative
    basic = _dd_toolkit_code_percent(text, "D2140")
    if basic:
        found["basic"] = basic
    major = _dd_toolkit_code_percent(text, "D5110")
    if major:
        found["major"] = major
    endo = _dd_toolkit_code_percent(text, "D3310")
    if endo:
        found["endo"] = endo
    perio = _dd_toolkit_code_percent(text, "D4341")
    if perio:
        found["perio"] = perio
    oral_surgery = _dd_toolkit_code_percent(text, "D7210")
    if oral_surgery:
        found["oral_surgery"] = oral_surgery
    missing_tooth = _dd_toolkit_missing_tooth_clause(text)
    if missing_tooth:
        found["missing_tooth_clause"] = missing_tooth
    # Benefit Breakdown Diagnostic table, Waiting Period Met Date column.
    waiting = _dd_toolkit_table_met_date(text, "Diagnostic")
    if waiting:
        found["waiting_periods"] = "No" if waiting == "N/A" else waiting
    cob = _dd_toolkit_cob_payment_option(text)
    if cob:
        found["coordination_of_benefits"] = cob
    # Frequencies table: Percentage sub column from the Benefit Breakdown
    # "%" column of the code's row.
    periodic_exams = _dd_toolkit_code_percent(text, "D0120")
    if periodic_exams:
        found["periodic_exams"] = periodic_exams
    # Limitations sub column: the notes under the code's table.
    diagnostic_notes = " ".join(_dd_toolkit_section_notes(text, "Diagnostic"))
    if diagnostic_notes:
        found["periodic_exams_limitations"] = diagnostic_notes
    limited_exams = _dd_toolkit_code_percent(text, "D0140")
    if limited_exams:
        found["limited_exams"] = limited_exams
    if diagnostic_notes:
        found["limited_exams_limitations"] = diagnostic_notes
    # FMX/Pano: D0210, else D0330 (All Other Radiographs table).
    fmx_pano = _dd_toolkit_code_percent(text, "D0210") or _dd_toolkit_code_percent(
        text, "D0330"
    )
    if fmx_pano:
        found["fmx_pano_frequency"] = fmx_pano
    radiograph_note_list = _dd_toolkit_section_notes(text, "All Other Radiographs")
    radiograph_notes = " ".join(radiograph_note_list)
    if radiograph_notes:
        found["fmx_pano_frequency_limitations"] = radiograph_notes
    fmx_pano_shared = _dd_toolkit_fmx_pano_shared(radiograph_note_list)
    if fmx_pano_shared:
        found["fmx_pano_shared_freq"] = fmx_pano_shared
    pas = _dd_toolkit_code_percent(text, "D0220")
    if pas:
        found["pas_d0220"] = pas
    if pas or radiograph_note_list:
        found["pas_d0220_limitations"] = _dd_toolkit_pa_limitation(radiograph_note_list)
    bitewings = _dd_toolkit_code_percent(text, "D0274")
    if bitewings:
        found["bitewings_d0274"] = bitewings
    # Limitations: the table's first note.
    bitewing_notes = _dd_toolkit_section_notes(text, "Bitewing Radiographs")
    if bitewing_notes:
        found["bitewings_d0274_limitations"] = bitewing_notes[0]
    # Prophy: D1110 in the Preventive table; Limitations is the table's
    # first note (the prophylaxis one).
    prophy = _dd_toolkit_code_percent(text, "D1110")
    if prophy:
        found["prophy_coverage"] = prophy
    preventive_notes = _dd_toolkit_section_notes(text, "Preventive")
    if preventive_notes:
        found["frequency_d4910_d1110"] = _dd_toolkit_d4910_combined(preventive_notes)
        found["perio_maint_limitations"] = _dd_toolkit_perio_maint_limitation(
            preventive_notes
        )
    if preventive_notes:
        found["prophy_limitations"] = preventive_notes[0]
    # Fluoride: D1206 in the Preventive table; Limitations is the table's
    # fluoride note. Its place in the list differs per plan.
    fluoride = _dd_toolkit_code_percent(text, "D1206")
    if fluoride:
        found["fluoride_d1206"] = fluoride
    fluoride_note = next(
        (note for note in preventive_notes if re.search(r"\bfluoride\b", note, re.IGNORECASE)),
        "",
    )
    if fluoride_note:
        found["fluoride_d1206_limitations"] = _dd_toolkit_without_age(fluoride_note)
        fluoride_age = _dd_toolkit_note_age_limit(fluoride_note)
        if fluoride_age:
            found["age_limit_fluoride"] = fluoride_age
    sealants = _dd_toolkit_code_percent(text, "D1351")
    if sealants:
        found["sealants_d1351"] = sealants
    sealant_notes = " ".join(_dd_toolkit_section_notes(text, "Sealants"))
    sealant_frequency = _dd_toolkit_frequency_clause(sealant_notes)
    if sealant_frequency:
        found["sealants_limitations"] = sealant_frequency
    sealant_age = _dd_toolkit_note_ages(sealant_notes)
    if sealant_age:
        found["age_limit_sealants"] = sealant_age
    perm_molars = _dd_toolkit_perm_molars(sealant_notes)
    if perm_molars:
        found["perm_molars_only"] = perm_molars
    # D2391: "%" from the Minor Restorative table; Limitations is the
    # frequency from the table's notes, or "No Frequency".
    composite = _dd_toolkit_code_percent(text, "D2391")
    if composite:
        found["posterior_composite_d2391"] = composite
    minor_notes = _dd_toolkit_section_notes(text, "Minor Restorative")
    if composite or minor_notes:
        found["posterior_composite_d2391_limitations"] = (
            _dd_toolkit_notes_frequency(_dd_toolkit_filling_notes(minor_notes))
        )
    # Endo D3310: "%" from the Endodontics table; Limitations is the
    # frequency from the table's notes, or "No Frequency".
    endo_d3310 = _dd_toolkit_code_percent(text, "D3310")
    if endo_d3310:
        found["endo_d3310"] = endo_d3310
    endo_notes = _dd_toolkit_section_notes(text, "Endodontics")
    if endo_d3310 or endo_notes:
        found["endo_d3310_limitations"] = _dd_toolkit_notes_frequency(endo_notes)
    # Extractions: "%" from the code row; Limitations is the frequency from
    # the table's notes, or "No Frequency".
    for code, table, key in (
        ("D7140", "Simple Extractions", "simple_extraction_d7140"),
        ("D7210", "Other Oral Surgery", "surgical_extraction_d7210"),
    ):
        percent = _dd_toolkit_code_percent(text, code)
        if percent:
            found[key] = percent
        table_notes = _dd_toolkit_section_notes(text, table)
        if percent or table_notes:
            found[f"{key}_limitations"] = _dd_toolkit_notes_frequency(table_notes)
    perio_maint = _dd_toolkit_code_percent(text, "D4910")
    if perio_maint:
        found["perio_maint"] = perio_maint
    # SRP: D4341 in the Periodontics table; Limitations is the table's last note.
    srp = _dd_toolkit_code_percent(text, "D4341")
    if srp:
        found["srp_d4341"] = srp
    perio_notes = _dd_toolkit_section_notes(text, "Periodontics")
    if perio_notes:
        found["srp_d4341_limitations"] = perio_notes[-1]
    # D4381: "%" from the Periodontics table. When covered, Limitations is
    # the frequency from a note about D4381 / Arestin, else "No info on web";
    # empty when not covered.
    arestin = _dd_toolkit_code_percent(text, "D4381")
    if arestin:
        found["arestin_d4381"] = arestin
    if arestin and arestin != "Not Covered":
        found["arestin_d4381_limitations"] = _dd_toolkit_arestin_limitation(perio_notes)
    fmd = _dd_toolkit_code_percent(text, "D4355")
    if fmd:
        found["fmd_d4355"] = fmd
    # Limitations: the carrier gives no D4355 frequency on the web. The
    # "Prophylaxes (cleanings)" note is about cleanings, not D4355.
    if fmd:
        found["fmd_d4355_limitations"] = "No info on web"
    # D2740: "%" from the Major Restorative table; Limitations is the
    # table's note with the crown frequency.
    crown = _dd_toolkit_code_percent(text, "D2740")
    if crown:
        found["crown_d2740"] = crown
    major_notes = _dd_toolkit_section_notes(text, "Major Restorative")
    crowns_downgrade = _dd_toolkit_crowns_downgrade(text, crown, major_notes)
    if crowns_downgrade:
        found["crowns_downgrade"] = crowns_downgrade
    if crown and major_notes:
        found["crown_d2740_limitations"] = _dd_toolkit_crown_limitation(major_notes)
    # D2950: same table and rule as D2740.
    buildup = _dd_toolkit_code_percent(text, "D2950")
    if buildup:
        found["buildup_d2950"] = buildup
    if buildup and major_notes:
        found["buildup_d2950_limitations"] = _dd_toolkit_crown_limitation(major_notes)
    prep_or_seat = _dd_toolkit_paid_at_prep_or_seat(text)
    if prep_or_seat:
        found["paid_at_prep_or_seat"] = prep_or_seat
    quads = _dd_toolkit_quads_per_day(text)
    if quads:
        found["quads_allowed_one_day"] = quads
    # D5110: "%" from the Prosthodontics table; Limitations is the table's
    # second note (counted like Fluoride's third note).
    denture = _dd_toolkit_code_percent(text, "D5110")
    if denture:
        found["denture_d5110"] = denture
    prostho_notes = _dd_toolkit_section_notes(text, "Prosthodontics")
    # The note about dentures; when none names them, the second note.
    denture_note = next(
        (note for note in prostho_notes if re.search(r"\bdentures?\b", note, re.IGNORECASE)),
        prostho_notes[1] if len(prostho_notes) >= 2 else "",
    )
    if denture and denture_note:
        found["denture_d5110_limitations"] = denture_note
    # D6010: "%" from the Implants table; Limitations is the table's first note.
    implant = _dd_toolkit_code_percent(text, "D6010")
    if implant:
        found["implant_d6010"] = implant
    implant_notes = _dd_toolkit_section_notes(text, "Implants")
    if implant_notes:
        found["implant_d6010_limitations"] = implant_notes[0]
    # D6057: "%" from the Coverages search results; Limitations is the
    # Implants table's first note.
    abutment = _dd_toolkit_coverage_code_value(text, "D6057")
    if abutment:
        found["abutment_d6057"] = abutment
    if implant_notes:
        found["abutment_d6057_limitations"] = implant_notes[0]
    # D6058: same as D6057.
    implant_crown = _dd_toolkit_coverage_code_value(text, "D6058")
    if implant_crown:
        found["implant_crown_d6058"] = implant_crown
    if implant_notes:
        found["implant_crown_d6058_limitations"] = implant_notes[0]
    palliative = _dd_toolkit_code_percent(text, "D9110")
    if palliative:
        found["palliative_d9110"] = palliative
    # Limitations: frequency from the Diagnostic table's notes, or "No Frequency".
    diagnostic_note_list = _dd_toolkit_section_notes(text, "Diagnostic")
    if palliative or diagnostic_note_list:
        found["palliative_d9110_limitations"] = _dd_toolkit_notes_frequency(
            diagnostic_note_list
        )
    # D9223: "%" from the Other Basic Services table; Limitations is the
    # frequency in the table's first note, or "No Frequency".
    sedation = _dd_toolkit_code_percent(text, "D9223")
    if sedation:
        found["sedation_d9223"] = sedation
    other_basic_notes = _dd_toolkit_section_notes(text, "Other Basic Services")
    if sedation or other_basic_notes:
        found["sedation_d9223_limitations"] = _dd_toolkit_notes_frequency(
            other_basic_notes[:1]
        )
    # D9230: "%" from the Other Basic Services table. When covered,
    # Limitations is the frequency in the table's first note, else "No
    # Frequency"; "Not Covered" when the code is not covered.
    nitrous = _dd_toolkit_code_percent(text, "D9230")
    if nitrous:
        found["nitrous_d9230"] = nitrous
    if nitrous == "Not Covered":
        found["nitrous_d9230_limitations"] = "Not Covered"
    elif nitrous or other_basic_notes:
        found["nitrous_d9230_limitations"] = _dd_toolkit_notes_frequency(
            other_basic_notes[:1]
        )
    # D9944: "%" from the Periodontics table; Limitations is the table's first note.
    nightguard = _dd_toolkit_code_percent(text, "D9944")
    if nightguard:
        found["nightguard_d9944"] = nightguard
    if perio_notes:
        found["nightguard_d9944_limitations"] = perio_notes[0]
    # Orthodontics: D8080 in the Orthodontic Services table.
    ortho = _dd_toolkit_code_percent(text, "D8080")
    if ortho:
        found["orthodontics_coverage"] = ortho
    ortho_age = _dd_toolkit_ortho_max_age(text)
    if ortho_age:
        found["ortho_age_limits"] = ortho_age
    # History: service dates per label, "No History" when there are none.
    office_visit = _dd_toolkit_office_visit(layout_pages)
    routine_dates = _dd_toolkit_routine_dates(layout_pages, text)
    for key, label in (
        ("exam", "exam"),
        ("prophy", "adult cleaning"),
        ("bitewings", "bitewings"),
        ("fluoride", "fluoride"),
        ("pano_fmx", "full mouth x-rays"),
    ):
        history = _dd_toolkit_history(office_visit.get(label), routine_dates.get(label))
        if history:
            found[key] = history
    # D7953: value after the code in the Coverages search results. The
    # carrier gives no frequency to TPA callers, so Limitations stays empty.
    bone_graft = _dd_toolkit_coverage_code_value(text, "D7953")
    if bone_graft:
        found["bone_graft_d7953"] = bone_graft
    # Downgrades on Posterior Composites: all the Minor Restorative notes as
    # printed, the veneer one included.
    if minor_notes:
        found["downgrades_posterior_composites"] = " ".join(minor_notes)
    payor_id = _dd_toolkit_payor_id(text)
    if payor_id:
        found["payer_id"] = payor_id
    address = _dd_toolkit_mailing_address(layout_pages)
    if address:
        found["insurance_mailing_address"] = address
    return text, found


def _dd_ins_plan_fields(text, pages):
    """Mailing address, payer ID, provisions, maximums and deductibles.

    Read from the text layer first; screenshot-only prints read them again
    from OCR text and OCR'd page words.
    """
    found = {}
    address = _dd_ins_mailing_address(text)
    if address:
        found["insurance_mailing_address"] = address
    payer_id = _dd_ins_claim_payer_id(text)
    if payer_id:
        found["payer_id"] = payer_id
    company_phone = _dd_ins_insurance_company_phone(text)
    if company_phone:
        found["insurance_company_phone"] = company_phone
    # Plan provisions table: Provisions "COB Rule" -> its Description.
    # The table reader is shared with MetLife (same key/description layout).
    cob_rule = _metlife_provision_value(pages, "cob rule")
    if cob_rule:
        found["coordination_of_benefits"] = cob_rule
    missing_tooth = _dd_ins_included_answer(
        _metlife_provision_value(pages, "missing tooth coverage")
    )
    if missing_tooth:
        found["missing_tooth_clause"] = missing_tooth
    waiting = _dd_ins_waiting_periods_answer(text)
    if waiting:
        found["waiting_periods"] = waiting
    benefit_year = _dd_ins_maximums_period(text)
    if benefit_year:
        found["calendar_or_fiscal_year"] = benefit_year
    annual_max = _dd_ins_individual_maximum(text)
    if annual_max:
        found["annual_max_amount"] = annual_max
    max_remaining = _dd_ins_individual_maximum(text, "remaining")
    if max_remaining:
        found["annual_max_remaining"] = max_remaining
    individual_deductible = _dd_ins_individual_deductible(text)
    if individual_deductible:
        found["individual_deductible"] = individual_deductible
    deductible_remaining = _dd_ins_individual_deductible(text, "remaining")
    if deductible_remaining:
        found["individual_deductible_met"] = deductible_remaining
    family_deductible = _dd_ins_period_row_amount(text, "Family Deductible")
    if family_deductible:
        found["family_deductible"] = family_deductible
    family_remaining = _dd_ins_period_row_amount(text, "Family Deductible", "remaining")
    if family_remaining:
        found["family_deductible_met"] = family_remaining
    # Family Deductible row first; a plan with only an Individual
    # Deductible row lists the treatment types there.
    deductible_applies = next(
        (
            types
            for who in ("Family", "Individual")
            for period in ("Calendar", "Fiscal", "Carryover")
            for types in [_dd_ins_treatment_types(pages, f"{period} {who} Deductible")]
            if types
        ),
        "",
    )
    if deductible_applies:
        found["deductible_applies_to"] = deductible_applies
    # Yes when Preventive is a Treatment type of the Calendar Individual
    # Maximum row (Maximums section), as MetLife answers it.
    max_types = _dd_ins_treatment_types(
        pages, "Calendar Individual Maximum"
    ) or _dd_ins_treatment_types(pages, "Fiscal Individual Maximum")
    if max_types:
        found["preventative_subject_to_annual_max"] = (
            "Yes" if re.search(r"\bpreventi?v", max_types, re.IGNORECASE) else "No"
        )
    return found


# Color of the band behind each procedure code heading in Benefits search.
_DD_INS_HEADING_BAND_RGB = (208, 235, 202)


def _dd_ins_heading_bands(image, scale):
    """(x0, top, x1, bottom) in points of the green procedure heading bands.

    image is the rendered page, scale its points per pixel. Found by color:
    listing the page's shapes takes far longer than rendering it.
    """
    import numpy

    step = 4  # every 4th pixel is enough for bands of 40pt and more
    pixels = numpy.asarray(image.convert("RGB"))[::step, ::step].astype(int)
    green = (abs(pixels - numpy.array(_DD_INS_HEADING_BAND_RGB)) <= 6).all(axis=2)
    rows = green.mean(axis=1) > 0.5
    bands = []
    start = None
    for y, is_band in enumerate(list(rows) + [False]):
        if is_band and start is None:
            start = y
        elif not is_band and start is not None:
            top, bottom = (edge * step * scale for edge in (start, y))
            if 20 < bottom - top < 80:
                columns = numpy.flatnonzero(green[start:y].any(axis=0))
                x0, x1 = (float(edge) * step * scale for edge in (columns[0], columns[-1]))
                bands.append((x0, top, x1, bottom))
            start = None
    return bands


def _dd_ins_heading_code(printed, read):
    """Procedure code of a heading, from the page OCR and close-up reads.

    printed is the word whole-page OCR gave ("D239)", "D1551", "" when it
    missed the heading); read(n) gives close-up n (0 or 1). A garbled word
    takes the first close-up that is a full code. A word that already looks
    like a code, or a missing one, is only changed when both close-ups agree.
    "" leaves the page as it was read.
    """
    def close_up(number):
        reading = read(number)
        return reading if re.fullmatch(r"D\d{4}", reading) else ""

    first = close_up(0)
    looks_like = _dd_ins_fix_codes(printed)
    if first and first == looks_like:
        return first
    if printed and not re.fullmatch(r"D\d{4}", looks_like):
        return first or close_up(1)
    return first if first and first == close_up(1) else ""


def _dd_ins_correct_headings(ocr_text, ocr_pages, headings):
    """Put the right code on headings whole-page OCR misread or missed.

    headings maps page index -> [(band, read)], read(n) giving close-up n of
    the band's code. Returns (text, pages) corrected.
    """
    lines = str(ocr_text or "").splitlines()
    cursor = 0
    missed = []
    pages = dict(ocr_pages)
    for page_index in sorted(headings):
        words = [dict(word) for word in pages.get(page_index) or []]
        for (x0, top, x1, bottom), read in headings[page_index]:
            in_band = [
                word for word in words
                if top <= (float(word["top"]) + float(word["bottom"])) / 2 <= bottom
            ]
            left_words = [
                word for word in in_band if float(word["x0"]) < x0 + (x1 - x0) * 0.12
            ]
            heading = min(left_words, key=lambda w: float(w["x0"]), default=None)
            printed = heading["text"] if heading else ""
            code = _dd_ins_heading_code(printed, read)
            if not code or code == printed:
                continue
            if heading:
                heading["text"] = code
                line_re = re.compile(rf"{re.escape(printed)}(?=$|\s+[^,]*%)")
                for n in range(cursor, len(lines)):
                    if line_re.match(lines[n]):
                        lines[n] = code + lines[n][len(printed):]
                        cursor = n + 1
                        break
                continue
            percent = next(
                (w for w in in_band if re.fullmatch(r"[\dOo]{1,3}%", str(w["text"]))), None
            )
            middle = (top + bottom) / 2
            row_top = float(percent["top"]) if percent else middle - 5
            words.append(
                {
                    "text": code,
                    "x0": x0 + 12,
                    "x1": x0 + 60,
                    "top": row_top,
                    "bottom": row_top + 10,
                }
            )
            missed.append(f"{code} {percent['text']}" if percent else code)
        pages[page_index] = words
    # Readers of the text look a code up by its line, so order is not needed.
    return "\n".join(lines + missed), pages


def _dd_ins_fix_ocr_headings(pdf_bytes, ocr_text, ocr_pages):
    """OCR text and words with the procedure code headings read close up.

    Whole-page OCR misreads some headings (D2391 as "D239)", D1351 as
    "D1551") and drops those with no percentage (D4381, D9230), which leaves
    the procedure's fields blank.
    """
    if not ocr_pages:
        return ocr_text, ocr_pages
    try:
        import pdfplumber
        import pytesseract

        def close_up(image, resolution, band):
            x0, top, x1, bottom = band
            box = (x0 + 6, top + 3, x0 + (x1 - x0) * 0.12, bottom - 3)
            return pytesseract.image_to_string(
                image.crop(tuple(int(edge * resolution / 72.0) for edge in box)),
                config="--psm 7 -c tessedit_char_whitelist=D0123456789",
            ).strip()

        def reader(page, band, first):
            # The second reading, seldom needed, uses a sharper render.
            return lambda number: (
                close_up(page.to_image(resolution=400).original, 400, band)
                if number
                else first
            )

        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            headings = {}
            for index in ocr_pages:
                if index >= len(pdf.pages):
                    continue
                page = pdf.pages[index]
                # Read now, so only one rendered page is held in memory.
                image = page.to_image(resolution=_OCR_RESOLUTION).original
                headings[index] = [
                    (band, reader(page, band, close_up(image, _OCR_RESOLUTION, band)))
                    for band in _dd_ins_heading_bands(image, 72.0 / _OCR_RESOLUTION)
                ]
            return _dd_ins_correct_headings(ocr_text, ocr_pages, headings)
    except Exception as error:  # Best effort: keep the page OCR.
        logger.warning("DD INS heading OCR skipped: %s", error)
        return ocr_text, ocr_pages


def extract_dd_ins_fields_from_pdf_bytes(pdf_bytes):
    """Fields read from a DD INS PDF. Field mappings are added per field.

    The DD INS portal print's first page is a screenshot (member table with
    Member ID), so the first image-only page is read with OCR.
    """
    text, _words, page_word_lists = _read_pdf_text_and_words(pdf_bytes)
    found = {"_plan_notes": []}
    found.update(_dd_ins_plan_fields(text, page_word_lists))
    # Page 1 (member header, Benefits overview) and the first page of each
    # Benefits search printout are screenshots. OCR them once, in page order.
    # --psm 6 reads a screenshot as one block of rows; the default page mode
    # misread "80%" as "go%" in the Benefits overview table.
    ocr_text, ocr_pages = _ocr_image_only_pages_words(
        pdf_bytes,
        page_word_lists,
        _DD_INS_OCR_MAX_PAGES,
        config="--psm 6",
        # Screenshot pages can carry a few table-border "-" in the text
        # layer; those pages are still image-only.
        max_text_words=1,
    )
    ocr_text, ocr_pages = _dd_ins_fix_ocr_headings(pdf_bytes, ocr_text, ocr_pages)
    # Text pages plus OCR'd screenshot pages, in page order, for layout readers.
    layout_pages = [
        ocr_pages.get(index, words) for index, words in enumerate(page_word_lists)
    ]
    if ocr_pages:
        for key, value in _dd_ins_plan_fields(ocr_text, layout_pages).items():
            found.setdefault(key, value)
        if "insurance_mailing_address" not in found:
            block = _dd_ins_ocr_mailing_block(pdf_bytes, layout_pages)
            address = _dd_ins_mailing_address(block)
            if address:
                found["insurance_mailing_address"] = address
            company_phone = _dd_ins_insurance_company_phone(block)
            if company_phone:
                found.setdefault("insurance_company_phone", company_phone)
    header_readers = _DD_INS_HEADER_READERS
    header = {key: reader(text) for key, reader in header_readers}
    for key, reader in header_readers:
        header[key] = header[key] or reader(ocr_text)
    text = "\n".join(part for part in (ocr_text, text) if part)
    # Subscriber / Spouse / Dependent: picks the matching Benefits search
    # block when a code has one per member group.
    member_type = _dd_ins_member_type(text)
    # _override_pms_subscriber_id: Member ID replaces the link Subscriber ID.
    found.update({key: value for key, value in header.items() if value})
    # Benefits overview rows can be in the page 1 screenshot or in the text
    # pages after it, so this reads the OCR text joined with the text layer.
    preventative = _dd_ins_overview_percent(text, "Preventive")
    if preventative:
        found["preventative"] = preventative
    basic = _dd_ins_overview_percent(text, "Restorative")
    if basic:
        found["basic"] = basic
    # "Prosthodontics; Fixed" comes before "Prosthodontics; Removable".
    major = _dd_ins_overview_percent(text, "Prosthodontics")
    if major:
        found["major"] = major
    endo = _dd_ins_overview_percent(text, "Endodontics")
    if endo:
        found["endo"] = endo
    perio = _dd_ins_overview_percent(text, "Periodontics")
    if perio:
        found["perio"] = perio
    oral_surgery = _dd_ins_overview_percent(text, "Oral & Maxillofacial Surgery")
    if oral_surgery:
        found["oral_surgery"] = oral_surgery
    # Benefits search: percentage printed after the procedure code.
    periodic_exams = _dd_ins_procedure_percent(text, "D0120")
    if periodic_exams:
        found["periodic_exams"] = periodic_exams
    periodic_limit = _dd_ins_procedure_limitation(layout_pages, "D0120", member_type)
    if periodic_limit:
        found["periodic_exams_limitations"] = periodic_limit
    limited_exams = _dd_ins_procedure_percent(text, "D0140")
    if limited_exams:
        found["limited_exams"] = limited_exams
    limited_limit = _dd_ins_procedure_limitation(layout_pages, "D0140", member_type)
    if limited_limit:
        found["limited_exams_limitations"] = limited_limit
    # The text layer prints this code as "00210".
    fmx_pano = _dd_ins_procedure_percent(text, "D0210")
    if fmx_pano:
        found["fmx_pano_frequency"] = fmx_pano
    fmx_pano_limit = _dd_ins_procedure_limitation(layout_pages, "D0210", member_type)
    if fmx_pano_limit:
        found["fmx_pano_frequency_limitations"] = fmx_pano_limit
    shared = _dd_ins_fmx_pano_shared(
        fmx_pano_limit or _dd_ins_procedure_limitation(layout_pages, "D0330", member_type)
    )
    if shared:
        found["fmx_pano_shared_freq"] = shared
    pas = _dd_ins_procedure_percent(text, "D0220")
    if pas:
        found["pas_d0220"] = pas
    pas_limit = _dd_ins_procedure_limitation(layout_pages, "D0220", member_type)
    if pas_limit:
        found["pas_d0220_limitations"] = pas_limit
    bitewings = _dd_ins_procedure_percent(text, "D0274")
    if bitewings:
        found["bitewings_d0274"] = bitewings
    bitewings_limit = _dd_ins_procedure_limitation(layout_pages, "D0274", member_type)
    if bitewings_limit:
        found["bitewings_d0274_limitations"] = bitewings_limit
    # The text layer prints D1110 as "01110" and D1120 as "01120".
    prophy_codes = ("D1110", "D1120")
    prophy = _dd_ins_codes_value(
        [(code, _dd_ins_procedure_percent(text, code)) for code in prophy_codes]
    )
    if prophy:
        found["prophy_coverage"] = prophy
    prophy_limit = _dd_ins_codes_value(
        [
            (code, _dd_ins_procedure_limitation(layout_pages, code, member_type))
            for code in prophy_codes
        ],
        separator="; ",
    )
    if prophy_limit:
        found["prophy_limitations"] = prophy_limit
    fluoride_codes = ("D1206", "D1208")
    fluoride = _dd_ins_codes_value(
        [(code, _dd_ins_procedure_percent(text, code)) for code in fluoride_codes]
    )
    if fluoride:
        found["fluoride_d1206"] = fluoride
    fluoride_limit = _dd_ins_codes_value(
        [
            (code, _dd_ins_procedure_limitation(layout_pages, code, member_type))
            for code in fluoride_codes
        ],
        separator="; ",
    )
    if fluoride_limit:
        found["fluoride_d1206_limitations"] = fluoride_limit
    fluoride_age = _dd_ins_procedure_age_limit(layout_pages, "D1206", member_type)
    if fluoride_age:
        found["age_limit_fluoride"] = fluoride_age
    sealants = _dd_ins_procedure_percent(text, "D1351")
    sealants_limit = _dd_ins_procedure_limitation(layout_pages, "D1351", member_type)
    # Printed with no percentage ("This procedure code could not be
    # recognized."): "-" with its Comments, as for D7953.
    if not sealants and _dd_ins_has_code(text, "D1351"):
        sealants = "-"
        sealants_limit = sealants_limit or _dd_ins_procedure_comments(layout_pages, "D1351")
    if sealants:
        found["sealants_d1351"] = sealants
    if sealants_limit:
        found["sealants_limitations"] = sealants_limit
    # Tooth code is only in the D1351 pop-up, a screenshot over the page.
    perm_molars = _dd_ins_procedure_tooth_code(
        layout_pages, "D1351", member_type
    ) or _dd_ins_popup_tooth_code(
        layout_pages + _dd_ins_popup_pages(pdf_bytes, page_word_lists, "D1351"),
        "D1351",
    )
    if perm_molars:
        found["perm_molars_only"] = perm_molars
    sealants_age = _dd_ins_procedure_age_limit(layout_pages, "D1351", member_type)
    if sealants_age:
        found["age_limit_sealants"] = sealants_age
    # The text layer prints D2391 as "02391".
    composite = _dd_ins_procedure_percent(text, "D2391")
    if composite:
        found["posterior_composite_d2391"] = composite
    composite_limit = _dd_ins_procedure_limitation(layout_pages, "D2391", member_type)
    if composite_limit:
        found["posterior_composite_d2391_limitations"] = composite_limit
    # Left blank when the PDF has no D2391 block (only listed in the tabs).
    if composite or _dd_ins_has_code(text, "D2391"):
        found["downgrades_posterior_composites"] = _dd_ins_downgrade_answer(text, "D2391")
    # The text layer prints D2740 as "02740".
    crown = _dd_ins_procedure_percent(text, "D2740")
    if crown:
        found["crown_d2740"] = crown
    crown_limit = _dd_ins_procedure_limitation(layout_pages, "D2740", member_type)
    if crown_limit:
        found["crown_d2740_limitations"] = crown_limit
    # Crowns Downgrade: "Covered" when D2740 (else D2751) has a percentage.
    crowns_downgrade = _dd_ins_crowns_downgrade(text)
    if crowns_downgrade:
        found["crowns_downgrade"] = crowns_downgrade
    # DD INS pays crowns on the seat date.
    found["paid_at_prep_or_seat"] = "Seat Date"
    # The text layer prints D2950 as "02950".
    buildup = _dd_ins_procedure_percent(text, "D2950")
    if buildup:
        found["buildup_d2950"] = buildup
    buildup_limit = _dd_ins_procedure_limitation(layout_pages, "D2950", member_type)
    if buildup_limit:
        found["buildup_d2950_limitations"] = buildup_limit
    # The text layer prints D3310 as "03310".
    endo_d3310 = _dd_ins_procedure_percent(text, "D3310")
    if endo_d3310:
        found["endo_d3310"] = endo_d3310
    endo_d3310_limit = _dd_ins_procedure_limitation(layout_pages, "D3310", member_type)
    if endo_d3310_limit:
        found["endo_d3310_limitations"] = endo_d3310_limit
    # The text layer prints D7140 as "07140".
    simple_extraction = _dd_ins_procedure_percent(text, "D7140")
    if simple_extraction:
        found["simple_extraction_d7140"] = simple_extraction
    simple_extraction_limit = _dd_ins_procedure_limitation(layout_pages, "D7140", member_type)
    if simple_extraction_limit:
        found["simple_extraction_d7140_limitations"] = simple_extraction_limit
    # The text layer prints D7210 as "07210".
    surgical_extraction = _dd_ins_procedure_percent(text, "D7210")
    if surgical_extraction:
        found["surgical_extraction_d7210"] = surgical_extraction
    surgical_extraction_limit = _dd_ins_procedure_limitation(layout_pages, "D7210", member_type)
    if surgical_extraction_limit:
        found["surgical_extraction_d7210_limitations"] = surgical_extraction_limit
    perio_maint = _dd_ins_procedure_percent(text, "D4910")
    if perio_maint:
        found["perio_maint"] = perio_maint
    perio_maint_limit = _dd_ins_procedure_limitation(layout_pages, "D4910", member_type)
    if perio_maint_limit:
        found["perio_maint_limitations"] = perio_maint_limit
    d4910_d1110 = _dd_ins_d4910_combined_d1110(perio_maint_limit)
    if d4910_d1110:
        found["frequency_d4910_d1110"] = d4910_d1110
    # The text layer prints D4341 as "04341".
    srp = _dd_ins_procedure_percent(text, "D4341")
    if srp:
        found["srp_d4341"] = srp
    srp_limit = _dd_ins_procedure_limitation(layout_pages, "D4341", member_type)
    if srp_limit:
        found["srp_d4341_limitations"] = srp_limit
    # D4381 Arestin, both cells: from the D4381 block when it is printed
    # ("Covered" with a percentage, else "Not Covered"); otherwise from D4341.
    # Arestin and quads are left blank when neither block is printed.
    has_d4341 = bool(srp or srp_limit) or _dd_ins_has_code(text, "D4341")
    arestin = ""
    if _dd_ins_procedure_percent(text, "D4381") or _dd_ins_has_code(text, "D4381"):
        arestin = _dd_ins_covered_answer(text, "D4381")
    elif has_d4341:
        arestin = "Covered" if srp else "Not Covered"
    if arestin:
        found["arestin_d4381"] = arestin
        found["arestin_d4381_limitations"] = arestin
    if has_d4341:
        found["quads_allowed_one_day"] = _dd_ins_quads_allowed(srp_limit)
    denture = _dd_ins_procedure_percent(text, "D5110")
    if denture:
        found["denture_d5110"] = denture
    denture_limit = _dd_ins_procedure_limitation(layout_pages, "D5110", member_type)
    if denture_limit:
        found["denture_d5110_limitations"] = denture_limit
    # The text layer prints D6010 / D6057 as "06010" / "06057".
    implant = _dd_ins_procedure_percent(text, "D6010")
    if implant:
        found["implant_d6010"] = implant
    implant_limit = _dd_ins_procedure_limitation(layout_pages, "D6010", member_type)
    if implant_limit:
        found["implant_d6010_limitations"] = implant_limit
    abutment = _dd_ins_procedure_percent(text, "D6057")
    if abutment:
        found["abutment_d6057"] = abutment
    abutment_limit = _dd_ins_procedure_limitation(layout_pages, "D6057", member_type)
    if abutment_limit:
        found["abutment_d6057_limitations"] = abutment_limit
    # The text layer prints D6058 as "06058".
    implant_crown = _dd_ins_procedure_percent(text, "D6058")
    if implant_crown:
        found["implant_crown_d6058"] = implant_crown
    implant_crown_limit = _dd_ins_procedure_limitation(layout_pages, "D6058", member_type)
    if implant_crown_limit:
        found["implant_crown_d6058_limitations"] = implant_crown_limit
    palliative = _dd_ins_procedure_percent(text, "D9110")
    if palliative:
        found["palliative_d9110"] = palliative
    palliative_limit = _dd_ins_procedure_limitation(layout_pages, "D9110", member_type)
    if palliative_limit:
        found["palliative_d9110_limitations"] = palliative_limit
    # The text layer prints D9223 as "09223".
    sedation = _dd_ins_procedure_percent(text, "D9223")
    if sedation:
        found["sedation_d9223"] = sedation
    sedation_limit = _dd_ins_procedure_limitation(layout_pages, "D9223", member_type)
    if sedation_limit:
        found["sedation_d9223_limitations"] = sedation_limit
    # Nitrous: some plans print a "Description | Comments" table with no
    # percentage, others the usual Limitation column. Limitation first, then
    # Comments; a missing percentage is written as "-".
    found["nitrous_d9230"] = _dd_ins_procedure_percent(text, "D9230") or "-"
    nitrous_comments = (
        _dd_ins_procedure_limitation(layout_pages, "D9230", member_type)
        or _dd_ins_fix_codes(
            _dd_ins_procedure_column(layout_pages, "D9230", "comments", "", member_type)
        )
        or _dd_ins_procedure_comments(layout_pages, "D9230")
    )
    if nitrous_comments:
        found["nitrous_d9230_limitations"] = nitrous_comments
    # The text layer prints D9944 as "09944".
    nightguard = _dd_ins_procedure_percent(text, "D9944")
    nightguard_limit = _dd_ins_procedure_limitation(layout_pages, "D9944", member_type)
    # A printed block with no percentage ("This procedure code could not be
    # recognized.") is written as "-" with its Comments, as for D7953.
    if not nightguard and _dd_ins_has_code(text, "D9944"):
        nightguard = "-"
        nightguard_limit = nightguard_limit or _dd_ins_procedure_comments(
            layout_pages, "D9944"
        )
    if nightguard:
        found["nightguard_d9944"] = nightguard
    if nightguard_limit:
        found["nightguard_d9944_limitations"] = nightguard_limit
    # Orthodontics: D8080 (comprehensive ortho, adolescent) percentage and
    # its Age limits column ("None" -> "No Age Limit").
    ortho = _dd_ins_procedure_percent(text, "D8080")
    if not ortho and _dd_ins_has_code(text, "D8080"):
        ortho = "-"
    if ortho:
        found["orthodontics_coverage"] = ortho
    ortho_age = _dd_ins_procedure_age_limit(layout_pages, "D8080", member_type)
    if ortho_age:
        found["ortho_age_limits"] = ortho_age
    # History: latest date in each code's Service date column.
    for key, codes, empty_label in (
        ("exam", ("D0120", "D0140", "D0150"), "No History"),
        ("prophy", ("D1110", "D1120"), "No History"),
        ("bitewings", ("D0274",), "No History"),
        ("fluoride", ("D1206", "D1208"), "No History"),
        ("pano_fmx", ("D0210", "D0330"), "No History"),
    ):
        # Last two years of dates; Pano/FMX keeps every date.
        history = _dd_ins_service_history(
            layout_pages,
            codes,
            empty_label,
            member_type,
            years=None if key == "pano_fmx" else 2,
        )
        if history:
            found[key] = history
    ortho_deductible = _dd_ins_ortho_deductible(text, layout_pages)
    if ortho_deductible:
        found["ortho_deductible"] = ortho_deductible
    # Ortho lifetime maximum: Maximums row with Treatment type Orthodontics.
    ortho_max = _dd_ins_ortho_maximum_amount(text, "amount")
    if ortho_max:
        found["ortho_lifetime_max"] = ortho_max
    ortho_remaining = _dd_ins_ortho_maximum_amount(text, "remaining")
    if ortho_remaining:
        found["ortho_ltm_remaining"] = ortho_remaining
    fmd = _dd_ins_procedure_percent(text, "D4355")
    if fmd:
        found["fmd_d4355"] = fmd
    fmd_limit = _dd_ins_procedure_limitation(layout_pages, "D4355", member_type)
    if fmd_limit:
        found["fmd_d4355_limitations"] = fmd_limit
    # Bone graft: the portal often prints only a Comments line (no table and
    # no percentage), which is "Not Covered". "-" when D7953 is not printed.
    found["bone_graft_d7953"] = _dd_ins_procedure_percent(text, "D7953") or (
        "Not Covered" if _dd_ins_has_code(text, "D7953") else "-"
    )
    # Percentage and Limitations columns (not the single "note" cell).
    found["bone_graft_d7953_source"] = "columns"
    # Limitation column when printed, else the Comments line.
    graft_comments = _dd_ins_procedure_limitation(
        layout_pages, "D7953", member_type
    ) or _dd_ins_procedure_comments(layout_pages, "D7953")
    if graft_comments:
        found["bone_graft_d7953_limitations"] = graft_comments
    return text, found


# ---------------------------------------------------------------------------
# Mapped PDF sources: carriers read from a JSON mapping file instead of
# hand-written readers. Fields are keyed by the F-numbers of the Imagen BV
# form mapping doc (F1 Group Name ... F99 Insurance Company/Phone #). Each
# field has a rule; see _MAPPED_RULES for the rule types. Files live in
# imagen_mappings/<source>.json and are loaded at import.
# ---------------------------------------------------------------------------

# F-number -> form field key, from "Imagen New BV Form" (same numbering in
# the DD INS and DD ToolKit mapping docs). F98 Subscriber ID replaces the
# link's (PMS) Subscriber ID, as DD INS / DD ToolKit do.
IMAGEN_F_FIELD_KEYS = {
    1: "group_name",
    2: "group_number",
    3: "effective_date_of_plan",
    4: "provider_network_status",
    5: "calendar_or_fiscal_year",
    6: "annual_max_amount",
    7: "annual_max_remaining",
    8: "individual_deductible",
    9: "individual_deductible_met",
    10: "family_deductible",
    11: "family_deductible_met",
    12: "deductible_applies_to",
    13: "preventative_subject_to_annual_max",
    14: "preventative",
    15: "basic",
    16: "major",
    17: "endo",
    18: "perio",
    19: "oral_surgery",
    20: "missing_tooth_clause",
    21: "waiting_periods",
    22: "coordination_of_benefits",
    23: "periodic_exams",
    24: "periodic_exams_limitations",
    25: "limited_exams",
    26: "limited_exams_limitations",
    27: "fmx_pano_frequency",
    28: "fmx_pano_frequency_limitations",
    29: "fmx_pano_shared_freq",
    30: "pas_d0220",
    31: "pas_d0220_limitations",
    32: "bitewings_d0274",
    33: "bitewings_d0274_limitations",
    34: "prophy_coverage",
    35: "prophy_limitations",
    36: "fluoride_d1206",
    37: "fluoride_d1206_limitations",
    38: "age_limit_fluoride",
    39: "sealants_d1351",
    40: "sealants_limitations",
    41: "age_limit_sealants",
    42: "perm_molars_only",
    43: "posterior_composite_d2391",
    44: "posterior_composite_d2391_limitations",
    45: "downgrades_posterior_composites",
    46: "endo_d3310",
    47: "endo_d3310_limitations",
    48: "simple_extraction_d7140",
    49: "simple_extraction_d7140_limitations",
    50: "surgical_extraction_d7210",
    51: "surgical_extraction_d7210_limitations",
    52: "bone_graft_d7953",
    53: "bone_graft_d7953_limitations",
    54: "perio_maint",
    55: "perio_maint_limitations",
    56: "frequency_d4910_d1110",
    57: "srp_d4341",
    58: "srp_d4341_limitations",
    59: "quads_allowed_one_day",
    60: "arestin_d4381",
    61: "arestin_d4381_limitations",
    62: "fmd_d4355",
    63: "fmd_d4355_limitations",
    64: "crown_d2740",
    65: "crown_d2740_limitations",
    66: "crowns_downgrade",
    67: "buildup_d2950",
    68: "buildup_d2950_limitations",
    69: "paid_at_prep_or_seat",
    70: "denture_d5110",
    71: "denture_d5110_limitations",
    72: "implant_d6010",
    73: "implant_d6010_limitations",
    74: "abutment_d6057",
    75: "abutment_d6057_limitations",
    76: "implant_crown_d6058",
    77: "implant_crown_d6058_limitations",
    78: "palliative_d9110",
    79: "palliative_d9110_limitations",
    80: "sedation_d9223",
    81: "sedation_d9223_limitations",
    82: "nitrous_d9230",
    83: "nitrous_d9230_limitations",
    84: "nightguard_d9944",
    85: "nightguard_d9944_limitations",
    86: "orthodontics_coverage",
    87: "ortho_age_limits",
    88: "ortho_lifetime_max",
    89: "ortho_ltm_remaining",
    90: "ortho_deductible",
    91: "exam",
    92: "prophy",
    93: "bitewings",
    94: "fluoride",
    95: "pano_fmx",
    96: "insurance_mailing_address",
    97: "payer_id",
    98: "_override_pms_subscriber_id",
    99: "insurance_company_phone",
}

# Rule type of fields that a Python reader reads (DD INS, DD ToolKit, MetLife,
# Denticon). Such a rule only documents where the value comes from.
MAPPED_READER_RULE = "reader"
IMAGEN_MAPPINGS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "imagen_mappings")
# NH Dental has its own carriers, apart from Imagen. Their sources start with
# "nh_", so a rule for one never reaches the other.
NH_MAPPINGS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "nh_mappings")
NH_SOURCE_PREFIX = "nh_"


def _mapped_field_number(name):
    """"F23" / "f23" / 23 -> 23; None for anything else."""
    match = re.fullmatch(r"\s*[Ff]?(\d{1,3})\s*", str(name))
    return int(match.group(1)) if match else None


def load_carrier_mappings(directory=None):
    """{source: mapping} from imagen_mappings/*.json (drafts are skipped).

    A file looks like:
        {"source": "dd_il", "label": "DD IL", "payer": "DD IL",
         "ev_skip": ["plan_id"], "fields": {"F1": {"type": "label", ...}}}
    "extends": "<source>" starts from another file's keys and fields, for
    carriers whose PDFs have the same layout.
    """
    import json

    directory = directory or IMAGEN_MAPPINGS_DIR
    mappings = {}
    if not os.path.isdir(directory):
        return mappings
    for name in sorted(os.listdir(directory)):
        if not name.endswith(".json") or name.endswith(".draft.json"):
            continue
        path = os.path.join(directory, name)
        try:
            with open(path, encoding="utf-8") as handle:
                mapping = json.load(handle)
        except (OSError, ValueError) as error:
            logger.warning("Skipping mapping file %s: %s", name, error)
            continue
        source = str(mapping.get("source") or "").strip().lower()
        if not source:
            logger.warning("Skipping mapping file %s: no \"source\"", name)
            continue
        unknown = [
            field for field in (mapping.get("fields") or {})
            if _mapped_field_number(field) not in IMAGEN_F_FIELD_KEYS
        ]
        if unknown:
            logger.warning("Mapping %s: unknown fields %s", name, ", ".join(unknown))
        mappings[source] = mapping
    for source, mapping in list(mappings.items()):
        if not mapping.get("extends"):
            continue
        base = mappings.get(str(mapping["extends"]).strip().lower())
        if base is None or base.get("extends"):
            logger.warning("Mapping %s: cannot extend %r", source, mapping["extends"])
            del mappings[source]
            continue
        fields = {**(base.get("fields") or {}), **(mapping.get("fields") or {})}
        mappings[source] = {**base, **mapping, "fields": fields}
    return mappings


def _pdf_pages_without_any_text(pdf_bytes):
    """Number of pages when no page has a text layer, else 0. Quick, unlike
    pdfplumber on pages whose letters are drawn as thousands of curves."""
    try:
        import pypdfium2

        pdf = pypdfium2.PdfDocument(pdf_bytes)
        try:
            for index in range(len(pdf)):
                if pdf[index].get_textpage().count_chars():
                    return 0
            return len(pdf)
        finally:
            pdf.close()
    except Exception:
        return 0


# Pages of one upload read by Tesseract at the same time.
_MAPPED_OCR_WORKERS = min(4, os.cpu_count() or 1)


class _MappedDocument:
    """Text, per-page words and lines of one uploaded PDF, for mapping rules."""

    # The PDF's family members and which one is the link's patient ("" when
    # not found). Set by find_member; only per-member rules use them.
    members = ()
    member = ""
    procedure_blocks = None
    service_rows = None
    code_rows = None
    _tables = None

    @property
    def tables(self):
        """Ruled tables of all pages, read once: [[[cell text]]]. A cell
        merged into the one on its left (or above it) is None."""
        if self._tables is None:
            import pdfplumber

            with pdfplumber.open(io.BytesIO(self.pdf_bytes)) as pdf:
                self._tables = [table for page in pdf.pages for table in page.extract_tables()]
        return self._tables

    def find_member(self, patient, table):
        """Look up the patient {"name", "dob"} among the members in the
        "table" {"after", "before"}. True when only the birthdate differs."""
        patient = patient or {}
        self.members = _mapped_members(self, table)
        self.member, dob_differs = _mapped_find_member(
            self.members, patient.get("name"), patient.get("dob")
        )
        return dob_differs

    def __init__(self, pdf_bytes, ocr=True, ocr_max_pages=None):
        self.pdf_bytes = pdf_bytes
        textless_pages = _pdf_pages_without_any_text(pdf_bytes) if ocr else 0
        if textless_pages:
            text, page_word_lists = "", [[] for _ in range(textless_pages)]
        else:
            text, _words, page_word_lists = _read_pdf_text_and_words(pdf_bytes)
        self.pages = list(page_word_lists)
        if ocr:
            ocr_text, ocr_pages = _ocr_image_only_pages_words(
                pdf_bytes, page_word_lists, ocr_max_pages or _DD_TOOLKIT_OCR_MAX_PAGES,
                config="--psm 6", max_text_words=5,
                preprocess=_ocr_without_table_lines,
                workers=_MAPPED_OCR_WORKERS,
                check_content=not textless_pages,
            )
            self.pages = [ocr_pages.get(i, words) for i, words in enumerate(page_word_lists)]
            if ocr_text:
                text = ocr_text + "\n" + text
        self.text = text
        self.lines = [line.strip() for line in text.splitlines()]

    @classmethod
    def from_text(cls, text, pages=None):
        """A document from plain text (and optional page words), for tests."""
        doc = cls.__new__(cls)
        doc.pdf_bytes = b""
        doc.pages = list(pages or [])
        doc.text = text
        doc.lines = [line.strip() for line in text.splitlines()]
        return doc

    def lines_after(self, anchor):
        """Lines after the first line matching anchor (all lines if None)."""
        if not anchor:
            return self.lines
        anchor_re = re.compile(anchor, re.IGNORECASE)
        for index, line in enumerate(self.lines):
            if anchor_re.search(line):
                return self.lines[index + 1:]
        return []


_MAPPED_PICK_PATTERNS = {
    "percent": r"\b\d{1,3}\s*%",
    "money": r"\$\s*[\d,]+(?:\.\d+)?",
    # Also "$.00", without a digit before the point.
    "money_cents": r"\$\s*(?:\d[\d,]*)?\.\d{2}",
    "yes_no": r"\b(?:Yes|No)\b",
    "date": r"\b\d{1,2}/\d{1,2}/\d{2,4}\b",
    "na": r"\bN\s*/\s*A\b",
}


def _mapped_rule_label(doc, rule, values):
    """"Label: value" line; value is the rest of the line."""
    label = re.escape(str(rule["label"])).replace(r"\ ", r"\s+")
    pattern = re.compile(rf"^{label}\s*:?[ \t]*(.*)$", re.IGNORECASE)
    hits = [m.group(1).strip() for line in doc.lines_after(rule.get("after")) for m in [pattern.match(line)] if m]
    index = int(rule.get("occurrence", 1)) - 1
    return hits[index] if 0 <= index < len(hits) else ""


def _mapped_template(template, groups, value=""):
    """"{1} - {2}" / "{value}" filled from regex groups."""
    def fill(match):
        name = match.group(1)
        if name == "value":
            return value
        index = int(name)
        return (groups[index - 1] or "") if 0 < index <= len(groups) else ""

    return re.sub(r"\{(value|\d+)\}", fill, str(template))


def _mapped_rule_regex(doc, rule, values):
    """Regex over the text after "after"; group / template picks the value."""
    text = "\n".join(doc.lines_after(rule.get("after")))
    match = re.search(rule["pattern"], text, re.IGNORECASE | re.MULTILINE)
    if not match:
        return ""
    if rule.get("template"):
        return _mapped_template(rule["template"], match.groups()).strip()
    group = int(rule.get("group", 1 if match.groups() else 0))
    return (match.group(group) or "").strip()


def _mapped_row_tokens(line, pick):
    pattern = _MAPPED_PICK_PATTERNS.get(pick, pick)
    return [m.group(0).strip() for m in re.finditer(pattern, line, re.IGNORECASE)]


def _mapped_rule_table_row(doc, rule, values):
    """Token on a text row: the row starts with "row" (regex), tokens of
    type "pick" (percent / money / yes_no / date / na / a regex) are
    counted left to right, "index" picks one (negative counts from the
    end). "occurrence" picks the Nth matching row after "after", and above the
    line matching "before" if given.
    """
    row_re = re.compile(rf"^(?:{rule['row']})", re.IGNORECASE)
    rows = []
    for line in doc.lines_after(rule.get("after")):
        if rule.get("before") and re.search(rule["before"], line, re.IGNORECASE):
            break
        if row_re.match(line):
            rows.append(line)
    occurrence = int(rule.get("occurrence", 1)) - 1
    if not 0 <= occurrence < len(rows):
        return ""
    tokens = _mapped_row_tokens(rows[occurrence], rule.get("pick", "percent"))
    index = int(rule.get("index", 0))
    try:
        return tokens[index]
    except IndexError:
        return ""


def _mapped_rule_table_rows_where(doc, rule, values):
    """Names of the rows (between "after" and "before") whose picked token
    equals "equals" (or differs from "not_equals"), joined with ", ". The
    name is the text before the first token of type "name_until" (percent by
    default), cut at " - ". "none" is the value when the table has rows but
    no row qualifies; "prefix" goes before the names. "name" (regex, group 1)
    reads the name instead, and "with_value" adds the token after it.
    """
    lines = doc.lines_after(rule.get("after"))
    before = rule.get("before")
    names = []
    rows_seen = False
    for line in lines:
        if before and re.search(before, line, re.IGNORECASE):
            break
        tokens = _mapped_row_tokens(line, rule.get("pick", "yes_no"))
        index = int(rule.get("index", 0))
        try:
            token = tokens[index]
        except IndexError:
            continue
        rows_seen = True
        if "not_equals" in rule:
            if token.lower() == str(rule["not_equals"]).lower():
                continue
        elif token.lower() != str(rule.get("equals", "")).lower():
            continue
        name_until = rule.get("name_until", "percent")
        cut = re.search(_MAPPED_PICK_PATTERNS.get(name_until, name_until), line)
        name = (line[: cut.start()] if cut else line).split(" - ")[0].strip(" ,")
        if rule.get("name"):
            named = re.search(rule["name"], line, re.IGNORECASE)
            name = named.group(1) if named else name
        if name and rule.get("with_value"):
            name = f"{name} {token}"
        if name:
            names.append(name)
    if rows_seen and not names and "none" in rule:
        return str(rule["none"])
    return str(rule.get("prefix", "")) + ", ".join(names) if names else ""


def _mapped_column_records(doc, columns, align="center", starts=None):
    """Records of every table whose header row reads the given column names.

    Each word goes to the column whose heading centre is nearest. A record
    starts on a row with a word in the second column; rows with
    nothing there continue it (wrapped cells). Each record is
    {column name: text}.
    """
    records = []
    names = [str(name) for name in columns]
    name_tokens = [name.lower().split() for name in names]
    for words in doc.pages:
        rows = [sorted(row, key=lambda w: float(w["x0"])) for row in _cluster_word_rows(words)]
        centers = None
        for row in rows:
            tokens = [str(w["text"]).lower() for w in row]
            joined = " ".join(tokens)
            if centers is None:
                # Header row: every column name, in order. Cells are centred
                # under their heading, so a column is located by the centre
                # of its heading words.
                found_centers = []
                found_lefts = []
                position = 0
                for parts in name_tokens:
                    while position < len(tokens) and tokens[position:position + len(parts)] != parts:
                        position += 1
                    if position >= len(tokens):
                        break
                    first, last = row[position], row[position + len(parts) - 1]
                    found_centers.append((float(first["x0"]) + float(last["x1"])) / 2)
                    found_lefts.append(float(first["x0"]))
                    position += len(parts)
                if len(found_centers) == len(names):
                    centers = found_centers
                    lefts = found_lefts
                continue
            if re.search(r"\bPage\s+\d+\s+of\s+\d+\b", joined, re.IGNORECASE):
                centers = None
                continue
            cells = [[] for _ in names]
            for word in row:
                if align == "left":
                    # Left-aligned (web) tables: a word belongs to the last
                    # column whose heading starts at or before it.
                    x = float(word["x0"]) + 6
                    column = max([i for i, left in enumerate(lefts) if left <= x] or [0])
                else:
                    middle = (float(word["x0"]) + float(word["x1"])) / 2
                    column = min(range(len(centers)), key=lambda i: abs(centers[i] - middle))
                cells[column].append(str(word["text"]))
            if starts is not None:
                # Matched against the cells joined by tabs, so a rule can
                # look at several columns ("[^\t]+\tIn-").
                is_start = bool(cells[0]) and bool(
                    starts.match("\t".join(" ".join(cell) for cell in cells))
                )
            else:
                is_start = len(names) > 1 and bool(cells[1])
            if is_start:
                records.append([list(cell) for cell in cells])
            elif records:
                for i, cell in enumerate(cells):
                    records[-1][i].extend(cell)
    return [
        {name: " ".join(cell).strip() for name, cell in zip(names, record)}
        for record in records
    ]


def _mapped_rule_column(doc, rule, values):
    """Cell of a header table: the record whose first column starts with
    "row" (regex), value of column "column". "columns" lists the header
    names left to right, e.g. ["Procedure", "Frequency", "Age Limit",
    "Next Available"]. "column" can be a list: those cells joined with
    "join" ("; " by default). "align": "left" for left-aligned tables; "starts"
    (regex on the row's cells joined by tabs) marks the rows that begin a
    record (otherwise any row with text
    in the second column does).
    """
    columns = rule["columns"]
    row_re = re.compile(rf"^(?:{rule['row']})", re.IGNORECASE)
    starts = re.compile(rf"^(?:{rule['starts']})", re.IGNORECASE) if rule.get("starts") else None
    for record in _mapped_column_records(doc, columns, rule.get("align", "center"), starts):
        if row_re.match(record[columns[0]]):
            wanted = rule["column"]
            if isinstance(wanted, list):
                # Several cells of the row (one field marked on each).
                cells = [record.get(name, "").strip() for name in wanted]
                return str(rule.get("join", "; ")).join(cell for cell in cells if cell)
            return record.get(wanted, "")
    return ""


def _mapped_code_line_index(lines, code):
    """Index of the line starting with the procedure code, or None."""
    code_re = re.compile(rf"^\s*(?:[\[\]|IJ]\s*)?{re.escape(code)}\b", re.IGNORECASE)
    for index, line in enumerate(lines):
        if code_re.match(line):
            return index
    return None


def _mapped_code_value(lines, code, strategy):
    index = _mapped_code_line_index(lines, code)
    if index is None:
        return None
    if strategy == "same_line":
        rest = lines[index]
        percent = re.search(r"\b(\d{1,3})\s*%", rest)
        if percent:
            return f"{int(percent.group(1))}%"
        if re.search(r"\bnot\s+covered\b", rest, re.IGNORECASE):
            return "Not Covered"
        return ""
    # class_header: the code is listed under a class row "80% No N/A N/A"
    # (percent then the Deductible Waived Yes/No). A wrapped class name
    # puts it at the end of a line: "Pros, and Services 50% No N/A N/A".
    for line in reversed(lines[:index]):
        header = re.search(r"\b(\d{1,3})\s*%\s+(?:Yes|No)\b", line, re.IGNORECASE)
        if header:
            return f"{int(header.group(1))}%"
    return ""


def _mapped_rule_code_percent(doc, rule, values):
    """Percentage of procedure code(s). strategy "same_line" reads the code
    row ("D2740 Crown 50% N/A"); "class_header" reads the benefit-class row
    above the code list ("80% No N/A N/A" then "D7210 EXTRACTION ...").
    A code that is not printed gives "not_found" (e.g. "Not Covered").
    Several codes with one value give it once; different values give
    "D1110-100%, D1120-80%".
    """
    codes = rule.get("codes") or [rule["code"]]
    lines = doc.lines_after(rule.get("after"))
    strategy = rule.get("strategy", "class_header")
    results = []
    for code in codes:
        value = _mapped_code_value(lines, code, strategy)
        if value is None:
            value = rule.get("not_found", "")
        results.append((code, value))
    distinct = {value for _code, value in results if value}
    if len(distinct) <= 1:
        return next(iter(distinct), "")
    return ", ".join(f"{code}-{value}" for code, value in results if value)


def _mapped_rule_highlighted(doc, rule, values):
    """Which of "options" is printed in a colour (the selected tab)."""
    import pdfplumber

    options = [str(option) for option in rule["options"]]
    first_words = {option.split()[0].lower() for option in options}
    pages = [
        index for index, words in enumerate(doc.pages)
        if any(str(w.get("text", "")).lower() in first_words for w in words)
    ]
    try:
        with pdfplumber.open(io.BytesIO(doc.pdf_bytes)) as pdf:
            for index in pages:
                words = pdf.pages[index].extract_words(extra_attrs=["non_stroking_color"])
                for row in _cluster_word_rows(words):
                    row = sorted(row, key=lambda w: float(w["x0"]))
                    text = " ".join(str(w["text"]) for w in row)
                    if not all(option.lower() in text.lower() for option in options):
                        continue
                    for option in options:
                        size = len(option.split())
                        for start in range(len(row) - size + 1):
                            chunk = row[start:start + size]
                            if " ".join(str(w["text"]) for w in chunk).lower() != option.lower():
                                continue
                            colour = chunk[0].get("non_stroking_color")
                            if colour and any(float(c) > 0.05 for c in colour) and len(set(colour)) > 1:
                                return option
    except Exception:
        logger.exception("Mapped highlighted rule failed")
    return ""


def _mapped_rule_waiting_from_dates(doc, rule, values):
    """Waiting period from a row of coverage effective dates: the first
    date is the base (Preventive); a later date means a waiting period of
    that many months. "No" when all dates match.
    """
    row_re = re.compile(rf"^(?:{rule.get('row', '.')})", re.IGNORECASE)
    for line in doc.lines_after(rule.get("after")):
        dates = re.findall(r"\b(\d{1,2})/(\d{1,2})/(\d{2,4})\b", line)
        if len(dates) < 2 or not row_re.match(line):
            continue
        def months(date):
            month, _day, year = (int(part) for part in date)
            year += 2000 if year < 100 else 0
            return year * 12 + month
        base = months(dates[0])
        later = sorted({months(date) - base for date in dates[1:] if months(date) > base})
        if not later:
            return "No"
        return "Yes - " + ", ".join("%d months" % gap for gap in later)
    return ""


def _mapped_rule_fixed(doc, rule, values):
    return str(rule.get("value", ""))


def _mapped_rule_switch(doc, rule, values):
    """Value from another field: "cases" maps its value to this field's
    value; "else" is used otherwise. {"field": "F50", "cases":
    {"Not Covered": "Not Covered"}, "else": "No info on web"}.
    """
    number = _mapped_field_number(rule["field"])
    other = str(values.get(IMAGEN_F_FIELD_KEYS.get(number, ""), "") or "")
    for case, value in (rule.get("cases") or {}).items():
        if other.strip().lower() == str(case).strip().lower():
            return str(value)
    if not other.strip() and "empty" in rule:
        return str(rule["empty"])
    return str(rule.get("else", ""))


def _mapped_name_tokens(name):
    """"Doe, Jane A" / "JANE A DOE" -> ["jane", "a", "doe"]."""
    text = str(name or "").strip()
    if "," in text:
        last, first = text.split(",", 1)
        text = first + " " + last
    return re.findall(r"[^\W\d_]+", re.sub(r"['’.]", "", text).casefold())


def _mapped_member_records(lines, before=None):
    """Rows of a per-member table as [{"name", "lines"}]. A row starts on
    the line with the amounts; a long name goes on below it, up to
    "Start <date>": "ROBIN $.00 ..." / "SAMPLE" / "Start 02/01/2021".
    """
    records = []
    for line in lines:
        if before and re.search(before, line, re.IGNORECASE):
            break
        first = re.search(_MAPPED_PICK_PATTERNS["money_cents"], line)
        if first:
            records.append({"name": line[:first.start()].strip(), "lines": [line], "open": True})
        elif records:
            record = records[-1]
            if re.match(r"(?:Start|End)\b", line, re.IGNORECASE):
                record["open"] = False
            elif record["open"]:
                record["name"] = (record["name"] + " " + line).strip()
            record["lines"].append(line)
    return records


def _mapped_members(doc, table):
    """[(name, birthdate)] of a family PDF. Names come from the per-member
    table ("Name and Coverage Dates"), i.e. its rows with a Start date; the
    birthdate from the "Birthdate" line under the same name, "" if none.
    """
    birthdates = {}
    for name, line in zip(doc.lines, doc.lines[1:]):
        match = re.match(r"Birthdate\s+(\d{1,2}/\d{1,2}/\d{4})\s*$", line, re.IGNORECASE)
        if match:
            birthdates.setdefault(name.casefold(), match.group(1))
    return [
        (record["name"], birthdates.get(record["name"].casefold(), ""))
        for record in _mapped_member_records(doc.lines_after(table.get("after")), table.get("before"))
        if any(re.match(r"Start\b", line, re.IGNORECASE) for line in record["lines"])
    ]


_NAME_SUFFIXES = {"jr", "sr", "ii", "iii", "iv"}


def _mapped_same_person(patient_name, member_name):
    """Whether the file name's "Last, First [Middle]" is the PDF's "FIRST
    [M] LAST". Without a comma either order is accepted. Suffixes (Jr) are
    ignored; middle names count only when both names have one.
    """
    member = [t for t in _mapped_name_tokens(member_name) if t not in _NAME_SUFFIXES]
    wanted = [t for t in _mapped_name_tokens(patient_name) if t not in _NAME_SUFFIXES]
    if len(member) < 2 or len(wanted) < 2:
        return False
    if "," in str(patient_name):
        last = [
            t for t in _mapped_name_tokens(str(patient_name).split(",", 1)[0])
            if t not in _NAME_SUFFIXES
        ]
        orders = [wanted] if last and member[-len(last):] == last else []
        last_size = len(last)
    else:
        orders = [wanted[i:] + wanted[:i] for i in range(len(wanted))]
        last_size = 1
    for order in orders:
        if order[0] != member[0] or order[-1] != member[-1]:
            continue
        middle, other = order[1:-last_size], member[1:-last_size]
        if not middle or not other or middle[0][0] == other[0][0]:
            return True
    return False


def _mapped_find_member(members, patient_name, patient_dob):
    """(name as printed, dob_differs) of the member who is the patient, or
    ("", False). The name decides; the birthdate settles namesakes, and
    accepts another first name (nickname) with the same last name.
    """
    dob = _format_mmddyyyy(patient_dob)
    same_name = [m for m in members if _mapped_same_person(patient_name, m[0])]
    if len(same_name) == 1:
        name, birthdate = same_name[0]
        return name, bool(dob and birthdate and _format_mmddyyyy(birthdate) != dob)
    if not dob:
        return "", False
    if same_name:
        candidates = same_name
    else:
        wanted = _mapped_name_tokens(patient_name)
        candidates = [
            m for m in members
            if len(wanted) >= 2 and _mapped_name_tokens(m[0])[-1:] == wanted[-1:]
        ]
    same_dob = [m for m in candidates if _format_mmddyyyy(m[1]) == dob]
    return (same_dob[0][0], False) if len(same_dob) == 1 else ("", False)


def _mapped_rule_member_row(doc, rule, values):
    """Token on the patient's row of a per-member table (after "after").
    "pick" (money_cents by default) / "index" as in table_row; "row" reads a
    fixed row (e.g. "FAMILY") instead of the patient's.
    """
    for record in _mapped_member_records(doc.lines_after(rule.get("after")), rule.get("before")):
        if rule.get("row"):
            wanted = re.match(rule["row"], record["name"], re.IGNORECASE)
        else:
            wanted = doc.member and record["name"] == doc.member
        if wanted:
            tokens = _mapped_row_tokens(" ".join(record["lines"]), rule.get("pick", "money_cents"))
            index = int(rule.get("index", 0))
            return tokens[index] if -len(tokens) <= index < len(tokens) else ""
    return ""


def _mapped_rule_member_section(doc, rule, values):
    """"pattern" inside the patient's part of a section where each member's
    name is a line of its own. "empty" is the value when the patient is
    listed but the pattern is not found (e.g. "No History").
    """
    if not doc.member:
        return ""
    names = {name.casefold() for name, _birthdate in doc.members}
    inside = []
    listed = False
    current = False
    for line in doc.lines_after(rule.get("after")):
        if rule.get("before") and re.search(rule["before"], line, re.IGNORECASE):
            break
        if line.casefold() in names:
            current = line.casefold() == doc.member.casefold()
            listed = listed or current
        elif current:
            inside.append(line)
    if not listed:
        return ""
    match = re.search(rule["pattern"], "\n".join(inside), re.IGNORECASE | re.MULTILINE)
    return match.group(1).strip() if match else str(rule.get("empty", ""))


def _mapped_rule_remaining(doc, rule, values):
    """Field "of" (e.g. "F6") minus the amount read by rule "less", never
    below $0.00. A maximum that is not an amount ("None") is returned as is.
    """
    key = IMAGEN_F_FIELD_KEYS.get(_mapped_field_number(rule["of"]), "")
    total = str(values.get(key, "") or "").strip()
    amount = r"\d[\d,]*(?:\.\d+)?|\.\d+"
    limit = re.search(amount, total)
    if not limit:
        return total
    less = rule["less"]
    used = re.search(amount, _MAPPED_RULES[less["type"]](doc, less, values))
    if not used:
        return ""
    left = Decimal(limit.group(0).replace(",", "")) - Decimal(used.group(0).replace(",", ""))
    return "$%.2f" % max(left, Decimal(0))


def _with_dashes_on_their_line(words):
    """The words, with each lone "-" given the top of the word before it.
    OCR boxes a dash by its ink, halfway down the line, so "00140 - Limit
    Eval" would be split into two rows. Text-layer dashes do not change.
    """
    result = []
    for word in words or []:
        if result and str(word.get("text", "")).strip() in ("-", "\u2013", "\u2014"):
            before = result[-1]
            if float(before["top"]) < float(word["top"]) < float(before["bottom"]):
                word = {**word, "top": before["top"]}
        result.append(word)
    return result


def _mapped_procedure_blocks(doc):
    """{code: [{"type", "percents", "comment", "covered"}]} from "Procedure
    Code Search" pages: a "00120 - Name" heading, column headings, then a
    row "00120 | Non-Ortho | 80% | 80% | 80% | comment" whose long cells
    wrap above and below the code. Codes are keyed as printed.
    """
    if doc.procedure_blocks is not None:
        return doc.procedure_blocks
    blocks = {}

    def close(rows, code_row):
        if code_row is None:
            return
        code = str(code_row[0]["text"])
        percents = [w for w in code_row if re.search(r"\d%$", str(w["text"]))][:3]
        words = [w for row in rows for w in row]
        if percents:
            type_end, comment_start = float(percents[0]["x0"]), float(percents[-1]["x1"])
        else:
            type_end = comment_start = float(code_row[0]["x1"]) + 60
        kind = " ".join(str(w["text"]) for w in words if float(w["x0"]) < max(type_end, 100))
        comment = " ".join(str(w["text"]) for w in words if float(w["x0"]) > comment_start)
        line = " ".join(str(w["text"]) for w in code_row)
        blocks.setdefault(code, []).append({
            "type": "Non-Ortho" if re.search(r"\bNon-", kind) else "Ortho",
            "percents": [re.search(r"\d{1,3}%$", str(w["text"])).group(0) for w in percents],
            "comment": comment.strip(),
            "covered": not re.search(r"\bnot a covered\b", line, re.IGNORECASE),
        })

    for words in doc.pages:
        rows, code_row, reading = [], None, False
        for row in _cluster_word_rows(_with_dashes_on_their_line(words)):
            row = sorted(row, key=lambda w: float(w["x0"]))
            texts = [str(w["text"]) for w in row]
            line = " ".join(texts)
            is_code = bool(re.fullmatch(r"D?\d{4,5}", texts[0]))
            heading = is_code and len(texts) > 1 and texts[1].startswith("-")
            if heading or re.match(r"(?:https?:|©|Code Search\b)", line):
                close(rows, code_row)
                rows, code_row, reading = [], None, False
            elif re.search(r"\bComments$", line) or line in ("PPO Premier", "Network"):
                # Column headings: the row's cells start below them.
                close(rows, code_row)
                rows, code_row, reading = [], None, True
            elif reading:
                rows.append(row)
                if is_code:
                    code_row = row
        close(rows, code_row)
    doc.procedure_blocks = blocks
    return blocks


_MAPPED_FREQUENCY_SENTENCE = re.compile(
    r"\bin an? (?:benefit|calendar) year\b|\b(?:year|month|week|day) intervals?\b"
    r"|\bper (?:lifetime|year|\d+)\b|\b(?:once|twice|\d+ times?)\b|\bon same day\b"
    r"|\blimited to \w+ placement\b",
    re.IGNORECASE,
)


def _mapped_rule_procedure(doc, rule, values):
    """Procedure code(s) on "Procedure Code Search" pages. "part":
    "percent" (network column "index", 0 = first), "comment" (whole text)
    or "frequency" (only the comment's frequency sentences, "No Frequency"
    when it has none). "prefer" is the row used when a code has both a
    "Non-Ortho" and an "Ortho" row. A code that is not printed gives "";
    codes with different values give "D1110-100%, D1120-80%".
    """
    part = rule.get("part", "percent")
    results = []
    for code in rule.get("codes") or [rule["code"]]:
        digits = re.sub(r"\D", "", str(code))
        blocks = _mapped_procedure_blocks(doc)
        rows = blocks.get("0" + digits) or blocks.get("D" + digits) or []
        prefer = str(rule.get("prefer", "Non-Ortho"))
        row = next((r for r in rows if r["type"] == prefer), rows[0] if rows else None)
        if row is None:
            value = ""
        elif not row["covered"]:
            value = "Not Covered"
        elif part == "percent":
            index = int(rule.get("index", 0))
            value = row["percents"][index] if index < len(row["percents"]) else ""
        elif part == "comment":
            value = row["comment"]
        else:
            sentences = re.split(r"(?<=\.)\s+", row["comment"])
            value = " ".join(s for s in sentences if _MAPPED_FREQUENCY_SENTENCE.search(s))
            value = value.rstrip(".") or "No Frequency"
        results.append((code, value))
    distinct = {value for _code, value in results if value}
    if len(distinct) <= 1:
        return next(iter(distinct), "")
    return ", ".join(f"{code}-{value}" for code, value in results if value)


def _mapped_grid(doc, title):
    """(column names, rows) of the ruled table whose first row is "title"
    (regex): a title row, a row of column names, then rows with a label in
    the first cell. Merged cells get the text of the cell they belong to.
    """
    for table in doc.tables:
        if len(table) < 3 or not re.match(title, str(table[0][0] or "").strip(), re.IGNORECASE):
            continue
        rows = []
        for row in table[1:]:
            cells = []
            for cell in row:
                merged = cell is None and cells
                cells.append(cells[-1] if merged else " ".join(str(cell or "").split()))
            rows.append(cells)
        return rows[0], rows[1:]
    return [], []


def _mapped_rule_grid(doc, rule, values):
    """Cell of a ruled table: "title", "row" and "column" are regexes;
    "pattern" (group 1) picks part of the cell. With "columns" (a list)
    instead of "column": the names of the columns whose value differs from
    "not_equals", joined with ", " ("none" when no column does, "prefix"
    before the names, "with_value" adds each value after its name).
    """
    names, rows = _mapped_grid(doc, rule["title"])
    cells = next((r for r in rows if re.match(rule["row"], r[0], re.IGNORECASE)), None)
    if cells is None:
        return ""

    def cell(column):
        for name, text in zip(names[1:], cells[1:]):
            if re.search(column, name, re.IGNORECASE):
                match = re.search(rule.get("pattern", r"(.*)"), text, re.IGNORECASE)
                return match.group(1).strip() if match else ""
        return ""

    if "columns" not in rule:
        return cell(rule["column"])
    read = [(column, cell(column)) for column in rule["columns"]]
    read = [(column, value) for column, value in read if value]
    if not read:
        return ""
    picked = [
        f"{column} {value}" if rule.get("with_value") else column
        for column, value in read
        if value.lower() != str(rule["not_equals"]).lower()
    ]
    if not picked:
        return str(rule.get("none", ""))
    return str(rule.get("prefix", "")) + ", ".join(picked)


# Benefit class ("Unit") of a service block -> field with that class's percent.
_MAPPED_UNIT_FIELDS = {"preventive": "F14", "basic": "F15", "major": "F16"}


def _mapped_service_block(doc, code):
    """{"details", "history", "info"} of the ruled block that lists a code
    in its first cell, or None:

        Sealants       | Benefit Plan Details      | History    | Eligibility
        D1351, D1353   | Unit: ... Frequency: ...  | No History | Not Eligible
                       | Additional Information ...

    A block that is not covered prints "Not Covered" as its details.
    """
    for table in doc.tables:
        if len(table[0]) < 2 or not re.search(rf"\b{re.escape(code)}\b", str(table[0][0] or "")):
            continue
        block = {"details": "", "history": "", "info": ""}
        header = [str(cell or "").strip().lower() for cell in table[0]]
        for row in table[0 if header[1] == "not covered" else 1:]:
            text = str(row[1] or "").strip()
            if text.lower().startswith("additional information"):
                block["info"] = text[len("additional information"):].strip()
            elif not block["details"]:
                block["details"] = " ".join(text.split())
                if "history" in header:
                    block["history"] = str(row[header.index("history")] or "").strip()
        return block
    return None


def _mapped_rule_service_block(doc, rule, values):
    """Procedure code(s) in ruled service blocks. "part": "percent" (that of
    the block's Unit, from F14 / F15 / F16), "frequency" ("No Frequency"
    when none is printed), "info" (Additional Information; "line" is a regex
    that picks its first matching line), "history" (dates
    newest first, else as printed) or "shared" (Yes when one block lists all
    the codes). A block that is not covered gives "Not Covered", a code that
    is not printed gives "". Different values give "D1110-100%, D1120-80%".
    """
    part = rule.get("part", "percent")
    codes = rule.get("codes") or [rule["code"]]
    results = []
    for code in codes:
        block = _mapped_service_block(doc, code)
        if block is None:
            continue
        details = block["details"]
        if part == "history":
            value = block["history"]
        elif re.match(r"not\s+covered\b", details, re.IGNORECASE):
            value = "Not Covered"
        elif part == "percent":
            unit = re.search(r"\bUnit:\s*(\w+)", details, re.IGNORECASE)
            field = _MAPPED_UNIT_FIELDS.get(unit.group(1).lower()) if unit else None
            value = values.get(IMAGEN_F_FIELD_KEYS.get(_mapped_field_number(field)), "")
        elif part == "info":
            lines = block["info"].splitlines()
            if rule.get("line"):
                lines = [n for n in lines if re.search(rule["line"], n, re.IGNORECASE)][:1]
            value = " ".join(" ".join(lines).split())
        elif part == "shared":
            value = str(all(_mapped_service_block(doc, other) == block for other in codes))
        else:
            frequency = re.search(r"\bFrequency:\s*(.+)$", details, re.IGNORECASE)
            value = frequency.group(1).strip().rstrip(".") if frequency else "None"
            value = "No Frequency" if value.lower() == "none" else value
        results.append((code, value))
    if part == "shared":
        return {"True": "Yes", "False": "No"}.get(results[0][1], "") if results else ""
    if part == "history":
        return _mapped_block_history([value for _code, value in results if value])
    distinct = {value for _code, value in results if value}
    if len(distinct) <= 1:
        return next(iter(distinct), "")
    return ", ".join(f"{code}-{value}" for code, value in results if value)


def _mapped_service_rows(doc):
    """[{"codes", "service", "type", "frequency", "info"}] from tables with
    the columns Contributing Procedures | Service | Benefit Type | Frequency
    | Additional Information.

    Borders are not always usable, so columns come from the words: the
    Benefit Type ("Type 1 - Preventive" / "Not Covered") is on the first line
    of every row, and Additional Information starts under "*Please Note:".
    """
    if doc.service_rows is not None:
        return doc.service_rows
    records = []
    info_left = None
    for words in doc.pages:
        record = None
        for row in _cluster_word_rows(words):
            row = sorted(row, key=lambda w: float(w["x0"]))
            texts = [str(w["text"]) for w in row]
            for word, text, following in zip(row, texts, texts[1:]):
                if text == "*Please" and following.startswith("Note"):
                    info_left = float(word["x0"]) - 3
            if info_left is None:
                continue
            start = next(
                (
                    i for i in range(len(row) - 1)
                    if float(row[i]["x0"]) < info_left
                    and re.match(r"Type \d|Not Covered", f"{texts[i]} {texts[i + 1]}")
                ),
                None,
            )
            if start is not None:
                record = {
                    "left": float(row[start]["x0"]), "codes": "", "service": "",
                    "type": "", "frequency": "", "info": "",
                }
                records.append(record)
            elif record is None:
                continue
            elif float(row[0]["x0"]) < 60 and not re.match(r"D\d{4}", texts[0]) and (
                # Section title ("Endodontics") or page heading.
                float(row[0]["x0"]) < record["left"] - 100
            ):
                record = None
                continue
            for i, word in enumerate(row):
                x = float(word["x0"])
                if x >= info_left:
                    column = "info"
                elif x < record["left"]:
                    is_code = re.match(r"D\d{4}", texts[i]) or texts[i] in ("Various", "Procedures")
                    column = "codes" if is_code else "service"
                elif start is not None and re.match(
                    r"(?:Type|\d\s*-?|-|\d?\s*-?\s*[A-Z][a-z]+|Not|Covered)$", texts[i]
                ) and x < record["left"] + 85:
                    column = "type"
                else:
                    column = "frequency"
                record[column] = (record[column] + " " + texts[i]).strip()
    doc.service_rows = records
    return records


def _mapped_rule_service_row(doc, rule, values):
    """Row of a Contributing Procedures table whose Service matches
    "service" (regex; spaces are ignored on the PDF side). "part": "percent"
    (that of its Benefit Type, from F14 / F15 / F16), "frequency", "info"
    or "codes". A row that is not covered gives "Not Covered".
    """
    part = rule.get("part", "percent")
    row = next(
        (
            r for r in _mapped_service_rows(doc)
            if re.fullmatch(rule["service"], re.sub(r"\s+", "", r["service"]), re.IGNORECASE)
        ),
        None,
    )
    if row is None:
        return ""
    if part == "codes":
        return row["codes"]
    if row["type"].lower().startswith("not covered"):
        return "Not Covered"
    if part == "percent":
        name = re.search(r"([A-Za-z]+)$", row["type"])
        field = _MAPPED_UNIT_FIELDS.get(name.group(1).lower()) if name else None
        return values.get(IMAGEN_F_FIELD_KEYS.get(_mapped_field_number(field)), "")
    return row[part]


def _mapped_rule_next_eligible(doc, rule, values):
    """"Next Eligible on 01/01/2027" from "Routine Exam 1/1/2027" lines after
    "after". "rows" lists the line labels; different values are given per
    label. Text such as "Not Covered" is kept.
    """
    found = []
    for label in rule["rows"]:
        for line in doc.lines_after(rule.get("after")):
            match = re.match(rf"{re.escape(label)}\s+(?!\()(\S.*)$", line, re.IGNORECASE)
            if match:
                date = _format_mmddyyyy(match.group(1))
                found.append((label, f"Next Eligible on {date}" if date else match.group(1).strip()))
                break
    if len({value for _label, value in found}) <= 1:
        return found[0][1] if found else ""
    return ", ".join(f"{label} - {value}" for label, value in found)


def _mapped_rule_field(doc, rule, values):
    """The value already read for another field, e.g. {"field": "F9"}. With
    "when" (regex) only if the PDF text has it."""
    if rule.get("when") and not re.search(rule["when"], doc.text, re.IGNORECASE):
        return ""
    return str(values.get(IMAGEN_F_FIELD_KEYS.get(_mapped_field_number(rule["field"]), ""), "") or "")


_MAPPED_MONTHS = (
    "january", "february", "march", "april", "may", "june", "july",
    "august", "september", "october", "november", "december",
)


def _mapped_dates(value):
    """Month names as numbers: "September 1, 2022" -> "09/01/2022",
    "January 1" -> "01/01"."""
    def number(match):
        month = _MAPPED_MONTHS.index(match.group(1).lower()) + 1
        year = f"/{match.group(3)}" if match.group(3) else ""
        return f"{month:02d}/{int(match.group(2)):02d}{year}"

    return re.sub(
        rf"\b({'|'.join(_MAPPED_MONTHS)})\s+(\d{{1,2}})\b(?:,\s*(\d{{4}}))?", number, value,
        flags=re.IGNORECASE,
    )


def _mapped_block_history(cells):
    """Dates in History cells, newest first; their text when there are none."""
    dates = {
        (int(year), int(month), int(day))
        for month, day, year in re.findall(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", " ".join(cells))
    }
    if dates:
        return ", ".join(f"{m:02d}/{d:02d}/{y}" for y, m, d in sorted(dates, reverse=True))
    return "; ".join(dict.fromkeys(" ".join(cell.split()) for cell in cells))


def _mapped_code_rows(doc, after):
    """{code: cells} of ruled tables with one row per procedure code:
    code, name, Covered, Allowance, Coverage %, Limitation, Applied to
    Deductible, Applied to Maximum. Rows before the title matching "after"
    are skipped (a code can also be listed in an earlier section).
    """
    if doc.code_rows is None:
        doc.code_rows = {}
    if after not in doc.code_rows:
        rows = {}
        started = not after
        for table in doc.tables:
            for cells in table:
                cells = [" ".join(str(cell or "").split()) for cell in cells]
                first = cells[0] if cells else ""
                if not started:
                    started = bool(re.match(after, first, re.IGNORECASE))
                elif re.fullmatch(r"D\d{4}", first) and len(cells) >= 3:
                    rows.setdefault(first, cells + [""] * (8 - len(cells)))
        doc.code_rows[after] = rows
    return doc.code_rows[after]


def _mapped_code_limitation(text, rule):
    """Limitation cell without its network: "In Network | 2 Per Calendar Year ~
    All Members To Any Age". "drop" (regex) leaves out "~" pieces, "drop_part"
    whole "|" parts; "pick" keeps only the pieces that match. A repeated part
    is written once. Nothing left gives "No Frequency" ("" with "pick").
    """
    def matches(name, value):
        return bool(rule.get(name)) and bool(re.search(rule[name], value, re.IGNORECASE))

    parts = []
    for part in text.split("|"):
        if matches("drop_part", part):
            continue
        pieces = [piece.strip() for piece in part.split("~")]
        pieces = [
            piece for piece in pieces
            if piece
            and not re.fullmatch(
                r"(?:in|out[- ]of)[- ]network|no frequency limitation", piece, re.IGNORECASE
            )
            and not matches("drop", piece)
            and (not rule.get("pick") or matches("pick", piece))
        ]
        value = " ~ ".join(pieces)
        if value and value not in parts:
            parts.append(value)
    return " | ".join(parts) or ("" if rule.get("pick") else "No Frequency")


def _mapped_code_row_value(cells, part, rule):
    if part in {"deductible", "maximum"}:
        return cells[6 if part == "deductible" else 7]
    if re.match(r"no\b", cells[2], re.IGNORECASE):
        return "Not Covered"
    if part == "percent":
        return cells[4]
    return _mapped_code_limitation(cells[5], rule)


def _mapped_rule_code_row(doc, rule, values):
    """Procedure "code" / "codes" in a table with one row per code (see
    _mapped_code_rows). "part": "percent", "limitation", "deductible",
    "maximum" (Yes / No) or "shared" (Yes when the codes have the same
    limitation). "Not Covered" when the row says No Coverage, "" when a code
    is not printed. Different values give "D1110-100%, D1120-80%".
    """
    rows = _mapped_code_rows(doc, rule.get("after", ""))
    codes = rule.get("codes") or [rule["code"]]
    part = rule.get("part", "percent")
    if part == "shared":
        limits = {_mapped_code_row_value(rows[c], "limitation", rule) for c in codes if c in rows}
        if any(code not in rows for code in codes):
            return ""
        return "Yes" if len(limits) == 1 else "No"
    return _dd_ins_codes_value(
        [(code, _mapped_code_row_value(rows[code], part, rule)) for code in codes if code in rows]
    )


def _mapped_rule_code_rows_where(doc, rule, values):
    """Names of the codes in "names" ({"D2140": "Basic"}) whose "part" (see
    code_row) matches the regex "matches". "none" when the rows are printed
    but none matches; "prefix" goes before the names; "with_value" adds the
    value after each name.
    """
    rows = _mapped_code_rows(doc, rule.get("after", ""))
    names = []
    seen = False
    for code, name in rule["names"].items():
        if code not in rows:
            continue
        seen = True
        value = _mapped_code_row_value(rows[code], rule.get("part", "limitation"), rule)
        if re.search(rule["matches"], value, re.IGNORECASE):
            names.append(f"{name} {value}" if rule.get("with_value") else name)
    if names:
        return str(rule.get("prefix", "")) + ", ".join(names)
    return str(rule.get("none", "")) if seen else ""


def _mapped_read_code(token):
    """Procedure code from an OCR token ("DO120", "po274"), else ""."""
    digits = str(token)[1:].translate(str.maketrans("OoQIl|SB", "00011158"))
    if re.match(r"[DdPpBbO0]", str(token)) and re.fullmatch(r"\d{4}", digits):
        return "D" + digits
    return ""


def _mapped_rule_code_history(doc, rule, values):
    """Start dates of "codes" in a "Start | End | Procedure" history table,
    newest first: "DOS D0120 12/07/2026, 05/22/2026, D0140 08/03/2026".
    "empty" is used when the table titled "printed" (regex) is in the PDF
    but lists none of the codes.
    """
    dates = {}
    row = re.compile(r"\b(\d{2}/\d{2}/\d{4})\b.{0,12}?\b\d{2}/\d{2}/\d{4}\s+(\S{5})(?=\s|$)")
    for line in doc.lines:
        match = row.search(line)
        code = _mapped_read_code(match.group(2)) if match else ""
        if code in rule["codes"]:
            dates.setdefault(code, set()).add(match.group(1))
    parts = [
        code + " " + ", ".join(
            sorted(dates[code], key=lambda d: (d[6:], d[:2], d[3:5]), reverse=True)
        )
        for code in rule["codes"] if code in dates
    ]
    if parts:
        return "DOS " + ", ".join(parts)
    printed = any(re.search(rule["printed"], line, re.IGNORECASE) for line in doc.lines)
    return str(rule.get("empty", "")) if printed else ""


def _mapped_rule_under_label(doc, rule, values):
    """Lines printed under "label" in its own column: "width" points wide, up
    to "lines" lines, ending at a gap. "page" (regex) must be on the page.
    """
    label = str(rule["label"]).lower().split()
    for words in doc.pages:
        if rule.get("page") and not re.search(
            rule["page"], " ".join(str(word["text"]) for word in words), re.IGNORECASE
        ):
            continue
        for row in _cluster_word_rows(words):
            row = sorted(row, key=lambda word: float(word["x0"]))
            tokens = [str(word["text"]).lower() for word in row]
            start = next(
                (n for n in range(len(tokens)) if tokens[n:n + len(label)] == label), None
            )
            if start is None:
                continue
            left = float(row[start]["x0"]) - 3
            bottom = float(row[start]["top"])
            column = [
                word for word in words
                if left <= float(word["x0"]) < left + float(rule["width"])
                and float(word["top"]) > bottom + 4
            ]
            lines = []
            for below in sorted(
                _cluster_word_rows(column), key=lambda r: min(float(w["top"]) for w in r)
            ):
                top = min(float(word["top"]) for word in below)
                if top - bottom > 22 or len(lines) == int(rule.get("lines", 3)):
                    break
                below = sorted(below, key=lambda word: float(word["x0"]))
                lines.append(" ".join(str(word["text"]) for word in below))
                bottom = top
            return "\n".join(lines)
    return ""


def _mapped_rule_first_of(doc, rule, values):
    """Value of the first of "rules" that finds one."""
    for option in rule["rules"]:
        value = _mapped_apply_post(
            _MAPPED_RULES[option["type"]](doc, option, values), option, values
        )
        if value:
            return value
    return ""


_MAPPED_RULES = {
    "label": _mapped_rule_label,
    "regex": _mapped_rule_regex,
    "table_row": _mapped_rule_table_row,
    "table_rows_where": _mapped_rule_table_rows_where,
    "column": _mapped_rule_column,
    "code_percent": _mapped_rule_code_percent,
    "highlighted": _mapped_rule_highlighted,
    "fixed": _mapped_rule_fixed,
    "switch": _mapped_rule_switch,
    "waiting_from_dates": _mapped_rule_waiting_from_dates,
    "member_row": _mapped_rule_member_row,
    "member_section": _mapped_rule_member_section,
    "remaining": _mapped_rule_remaining,
    "procedure": _mapped_rule_procedure,
    "grid": _mapped_rule_grid,
    "service_block": _mapped_rule_service_block,
    "service_row": _mapped_rule_service_row,
    "next_eligible": _mapped_rule_next_eligible,
    "field": _mapped_rule_field,
    "code_row": _mapped_rule_code_row,
    "code_rows_where": _mapped_rule_code_rows_where,
    "code_history": _mapped_rule_code_history,
    "under_label": _mapped_rule_under_label,
    "first_of": _mapped_rule_first_of,
}


def _mapped_money(value):
    """"$1500.0" -> "$1500.00" (no comma, like the other sources)."""
    number = re.search(r"[\d,]+(?:\.\d+)?", str(value or ""))
    if not number:
        return str(value or "")
    try:
        return "$%.2f" % Decimal(number.group(0).replace(",", ""))
    except InvalidOperation:
        return str(value or "")


def _mapped_bullets(value):
    """Bullet notes in a cell: "• A ... • B ..." -> ["A ...", "B ..."]."""
    parts = [part.strip() for part in re.split(r"\s*•\s*", str(value or ""))]
    return [part for part in parts if part]


def _mapped_frequency(note):
    """Frequency phrase of a note ("once in any 6 consecutive month
    period"), or "" when the note gives none."""
    clause = _dd_toolkit_frequency_clause(note)
    return clause if clause and clause != str(note or "").strip() else ""


def _mapped_apply_post(value, rule, values=None):
    """Post steps on a rule's value, in this order: one_line, bullet (+ bullet_next),
    frequency, extract (+ template), contains_map / else, times_field,
    add, dates, money, map, template, found / missing, default.
    """
    value = str(value or "").strip()
    if value and rule.get("one_line"):
        value = " ".join(value.split())
    if value and rule.get("bullet"):
        bullets = _mapped_bullets(value)
        pattern = re.compile(rule["bullet"], re.IGNORECASE)
        picked = ""
        for index, bullet in enumerate(bullets):
            if pattern.search(bullet):
                extra = bullets[index + 1:index + 1 + int(rule.get("bullet_next", 0))]
                picked = " ".join([bullet] + extra)
                break
        value = picked
    if value and rule.get("frequency"):
        value = _mapped_frequency(value)
    if value and rule.get("extract"):
        match = re.search(rule["extract"], value, re.IGNORECASE)
        if match and rule.get("extract_template"):
            value = _mapped_template(rule["extract_template"], match.groups()).strip()
        elif match:
            value = (match.group(1) if match.groups() else match.group(0)).strip()
        else:
            value = ""
    if value and rule.get("contains_map"):
        hit = next(
            (result for pattern, result in rule["contains_map"].items()
             if re.search(pattern, value, re.IGNORECASE)),
            None,
        )
        if hit is not None:
            value = str(hit)
        elif "else" in rule and rule.get("type") != "switch":
            value = str(rule["else"])
    if value and rule.get("times_field"):
        # "3" per family x the individual amount of another field.
        other = (values or {}).get(
            IMAGEN_F_FIELD_KEYS.get(_mapped_field_number(rule["times_field"]), ""), ""
        )
        count = re.search(r"\d+(?:\.\d+)?", value)
        amount = re.search(r"[\d,]+(?:\.\d+)?", str(other or ""))
        if count and amount:
            value = "$%.2f" % (
                Decimal(count.group(0)) * Decimal(amount.group(0).replace(",", ""))
            )
        else:
            value = ""
    if value and rule.get("add") and re.fullmatch(r"\d+", value):
        value = str(int(value) + int(rule["add"]))
    if value and rule.get("dates"):
        value = _mapped_dates(value)
    if value and rule.get("money"):
        value = _mapped_money(value)
    if value and rule.get("map"):
        lookup = {str(k).strip().lower(): v for k, v in rule["map"].items()}
        value = str(lookup.get(value.lower(), value))
    if value and rule.get("template"):
        if rule.get("type") != "regex":
            value = _mapped_template(rule["template"], (), value)
    if value and "found" in rule:
        value = str(rule["found"])
    if not value and "missing" in rule:
        value = str(rule["missing"])
    if not value and "default" in rule:
        value = str(rule["default"])
    return value


def network_choice(text):
    """"in" / "out" from what was typed in Provider Network Status
    ("In", "in network", "IN-NETWORK", "Out of network", "OON"), else ""."""
    text = str(text or "").strip().lower()
    if re.search(r"\bout(?![a-z])|\boon\b", text):
        return "out"
    if re.search(r"\bin(?![a-z])|\binn\b", text):
        return "in"
    return ""


NETWORK_STATUS_LABELS = {"in": "In-Network", "out": "Out-of-Network"}


def normalize_network_status(values, source):
    """For sources that read by network (Guardian, Principal), Provider Network
    Status typed as any In / Out variant becomes "In-Network" /
    "Out-of-Network". Other text and other sources are left as typed."""
    if not mapped_source_needs_network(source):
        return values
    label = NETWORK_STATUS_LABELS.get(network_choice(values.get("provider_network_status")))
    if label:
        values["provider_network_status"] = label
    return values


PATIENT_NOT_IN_PDF_NOTICE = (
    "{name} (name from the file name) was not found under Name and Coverage Dates "
    "in this PDF, so effective date, remaining amounts and history were left empty. "
    "Check that this is the right PDF."
)
PATIENT_DOB_DIFFERS_NOTICE = (
    "Filled for {name}, but the Patient DOB in the form is different from the "
    "birthdate in this PDF. Check that this is the same person."
)


def patient_from_upload(filename, form_name, form_dob):
    """{"name", "dob"} of the patient to look up in a family PDF. The name
    is the part of "<Patient Name> - <Payer>.pdf" before the dash; a file
    name without one falls back to the form's name, then the whole name."""
    stem = re.sub(r"\.pdf$", "", str(filename or "").strip(), flags=re.IGNORECASE)
    parts = re.split(r"\s+-\s*|\s*-\s+", stem, maxsplit=1)
    name = parts[0].strip() if len(parts) > 1 else ""
    return {"name": name or str(form_name or "").strip() or stem, "dob": form_dob}


def mapped_source_needs_network(source):
    """Whether a mapped source reads In- or Out-of-network values, so
    Provider Network Status must say In or Out before the upload."""
    return bool((mapped_pdf_source(source) or {}).get("network_from_status"))


def _mapped_rule_for_network(rule, network):
    """The rule with its "network" override for "in" / "out" applied."""
    override = (rule.get("network") or {}).get(network) if network else None
    if not override:
        return rule
    merged = dict(rule)
    merged.update(override)
    return merged


def _mapping_own_rules(mapping):
    """The fields a mapping reads itself: all but its "reader" fields."""
    return {
        name: rule
        for name, rule in ((mapping or {}).get("fields") or {}).items()
        if not (isinstance(rule, dict) and rule.get("type") == MAPPED_READER_RULE)
    }


def extract_reader_fields_with_mapping(
    pdf_bytes, reader, mapping, network="", patient=None
):
    """(text, found) of a Python reader, with the mapping's own rules on top.

    A rule that finds nothing leaves the reader's value in place.
    """
    text, found = reader(pdf_bytes)
    _text, found = extract_mapped_fields_from_pdf_bytes(
        pdf_bytes, mapping, network, patient, found=found
    )
    return text, found


def extract_mapped_fields_from_pdf_bytes(
    pdf_bytes, mapping, network="", patient=None, found=None
):
    """(text, found) for a mapped source; same shape as the other readers.

    Fields run in F-number order, so a "switch" can read a lower field.
    "network" ("in" / "out") picks each rule's "network" override.
    "patient" ({"name", "dob"}) picks the member of a "family_pdf" source.
    "found" holds values already read by a Python reader, if any.
    """
    doc = _MappedDocument(
        pdf_bytes, ocr=mapping.get("ocr", True), ocr_max_pages=mapping.get("ocr_max_pages")
    )
    found = {"_plan_notes": [], **(found or {})}
    if mapping.get("family_pdf"):
        dob_differs = doc.find_member(patient, mapping["family_pdf"])
        if dob_differs:
            found["_patient_notice"] = PATIENT_DOB_DIFFERS_NOTICE.format(name=doc.member)
        if not doc.member:
            found["_patient_notice"] = PATIENT_NOT_IN_PDF_NOTICE.format(
                name=(patient or {}).get("name") or "The patient"
            )
    fields = _mapping_own_rules(mapping)
    ordered = sorted(
        (number, rule)
        for name, rule in fields.items()
        for number in [_mapped_field_number(name)]
        if number in IMAGEN_F_FIELD_KEYS and isinstance(rule, dict)
    )
    for number, rule in ordered:
        key = IMAGEN_F_FIELD_KEYS[number]
        rule = _mapped_rule_for_network(rule, network)
        reader = _MAPPED_RULES.get(rule.get("type"))
        if reader is None:
            logger.warning("Mapping %s F%d: unknown rule type %r", mapping.get("source"), number, rule.get("type"))
            continue
        try:
            value = _mapped_apply_post(reader(doc, rule, found), rule, found)
        except Exception:
            logger.exception("Mapping %s F%d failed", mapping.get("source"), number)
            continue
        if value:
            found[key] = value
    return doc.text, found


CARRIER_MAPPINGS = load_carrier_mappings()
# Mapped sources join the PDF source dropdown and set (PMS) Payer.
PDF_SOURCE_CHOICES = PDF_SOURCE_CHOICES + tuple(
    (source, str(mapping.get("label") or source))
    for source, mapping in CARRIER_MAPPINGS.items()
    if source not in dict(PDF_SOURCE_CHOICES)
)
PDF_SOURCE_PAYERS.update(
    {
        source: str(mapping["payer"])
        for source, mapping in CARRIER_MAPPINGS.items()
        if mapping.get("payer")
    }
)
NH_CARRIER_MAPPINGS = {
    source: mapping
    for source, mapping in load_carrier_mappings(NH_MAPPINGS_DIR).items()
    if source.startswith(NH_SOURCE_PREFIX)
}
PDF_SOURCE_PAYERS.update(
    {
        source: str(mapping["payer"])
        for source, mapping in NH_CARRIER_MAPPINGS.items()
        if mapping.get("payer")
    }
)


class FormPage(NamedTuple):
    """One of the two forms. Only the name, address and carriers differ."""

    title: str
    menu_group: str
    path: str
    choices: tuple


IMAGEN_PAGE = FormPage(
    "Imagen Row Form", "Imagen Allocation Automation", "/imagen-row", PDF_SOURCE_CHOICES
)
NH_PAGE = FormPage(
    "NH Dental Form", "NH Allocation Automation", "/nh-dental",
    tuple(
        (source, str(mapping.get("label") or source))
        for source, mapping in NH_CARRIER_MAPPINGS.items()
    ),
)
FORM_PAGES = {page.path.strip("/"): page for page in (IMAGEN_PAGE, NH_PAGE)}


def mapped_pdf_source(source):
    """The mapping for a mapped source key, or None."""
    key = str(source or "").strip().lower()
    return CARRIER_MAPPINGS.get(key) or NH_CARRIER_MAPPINGS.get(key)


def mapped_ev_field_keys(mapping):
    """EV required keys for a mapped source: the EV list minus "ev_skip"."""
    skip = set(mapping.get("ev_skip") or [])
    return tuple(key for key in EV_FORM_FIELD_KEYS if key not in skip)


def pdf_reader_for_source(source, network="", patient=None):
    """Extractor for the selected PDF source dropdown value. "network"
    ("in" / "out") is used by mapped sources that read by network, "patient"
    ({"name", "dob"}) by mapped sources whose PDF lists the whole family."""
    mapping = mapped_pdf_source(source)
    python_reader = {
        PDF_SOURCE_DENTICON: extract_fields_from_pdf_bytes,
        PDF_SOURCE_METLIFE: extract_metlife_fields_from_pdf_bytes,
        PDF_SOURCE_DD_INS: extract_dd_ins_fields_from_pdf_bytes,
        PDF_SOURCE_DD_TOOLKIT: extract_dd_toolkit_fields_from_pdf_bytes,
        # An NH mapping names the reader it starts from: "reader": "dd_ins".
    }.get((mapping or {}).get("reader") or source)
    if python_reader:
        # Their mapping files describe the reader; only rules of another type
        # than "reader" change what is read.
        if not _mapping_own_rules(mapping):
            return python_reader
        return lambda pdf_bytes: extract_reader_fields_with_mapping(
            pdf_bytes, python_reader, mapping, network, patient
        )
    if mapping:
        return lambda pdf_bytes: extract_mapped_fields_from_pdf_bytes(
            pdf_bytes, mapping, network, patient
        )
    return extract_fields_from_pdf_bytes


def extract_metlife_fields_from_pdf_bytes(pdf_bytes):
    """Fields read from a MetLife portal PDF. Other MetLife mappings are added later."""
    text, _words, page_word_lists = _read_pdf_text_and_words(pdf_bytes)
    found = {"_plan_notes": []}
    found["payer_id"] = "65978"
    address = _metlife_mailing_address(text)
    help_phone = _metlife_help_phone(text)
    if not address or not help_phone:
        # The help block can be a screenshot on an image-only page.
        ocr_text = _ocr_image_only_pages_text(pdf_bytes, page_word_lists)
        address = address or _metlife_mailing_address(ocr_text)
        help_phone = help_phone or _metlife_help_phone(ocr_text)
    if address:
        found["insurance_mailing_address"] = address
    found["insurance_company_phone"] = (
        f"MetLife, {help_phone}" if help_phone else "MetLife"
    )
    group_name, group_number = _metlife_employer_group(page_word_lists)
    if group_name:
        found["group_name"] = group_name
    if group_number:
        found["group_number"] = group_number
    start_date = _metlife_start_date(page_word_lists)
    if start_date:
        found["effective_date_of_plan"] = start_date
    network_status = _metlife_provider_network_status(page_word_lists)
    if network_status:
        found["provider_network_status"] = network_status
    benefit_year = _metlife_benefit_period_year(page_word_lists)
    if benefit_year:
        found["calendar_or_fiscal_year"] = benefit_year
    missing_tooth = _metlife_missing_tooth_clause(page_word_lists)
    if missing_tooth:
        found["missing_tooth_clause"] = missing_tooth
    waiting_periods = _metlife_waiting_periods(page_word_lists)
    if waiting_periods:
        found["waiting_periods"] = waiting_periods
    prep_or_seat = _metlife_paid_at_prep_or_seat(page_word_lists)
    if prep_or_seat:
        found["paid_at_prep_or_seat"] = prep_or_seat
    coordination = _metlife_coordination_of_benefits(page_word_lists)
    if coordination:
        found["coordination_of_benefits"] = coordination
    fillings_downgrade = _metlife_fillings_downgrade(page_word_lists)
    if fillings_downgrade:
        found["downgrades_posterior_composites"] = fillings_downgrade
    crowns_downgrade = _metlife_crowns_downgrade(page_word_lists)
    if crowns_downgrade:
        found["crowns_downgrade"] = crowns_downgrade
    d4910_combined = _metlife_d4910_combined(page_word_lists)
    if d4910_combined:
        found["frequency_d4910_d1110"] = d4910_combined
    periodic_exams = _metlife_periodic_exams(page_word_lists)
    if periodic_exams:
        found["periodic_exams"] = periodic_exams
    periodic_limit = _metlife_periodic_exams_limitations(page_word_lists)
    if periodic_limit:
        found["periodic_exams_limitations"] = periodic_limit
    limited_exams = _metlife_limited_exams(page_word_lists)
    if limited_exams:
        found["limited_exams"] = limited_exams
    limited_limit = _metlife_limited_exams_limitations(page_word_lists)
    if limited_limit:
        found["limited_exams_limitations"] = limited_limit
    exam_history = _metlife_exam_history(page_word_lists)
    if exam_history:
        found["exam"] = exam_history
    prophy_history = _metlife_prophy_history(page_word_lists)
    if prophy_history:
        found["prophy"] = prophy_history
    bitewings_history = _metlife_bitewings_history(page_word_lists)
    if bitewings_history:
        found["bitewings"] = bitewings_history
    fluoride_history = _metlife_fluoride_history(page_word_lists)
    if fluoride_history:
        found["fluoride"] = fluoride_history
    pano_fmx_history = _metlife_pano_fmx_history(page_word_lists)
    if pano_fmx_history:
        found["pano_fmx"] = pano_fmx_history
    fmx_pano_limit = _metlife_fmx_pano_limitations(page_word_lists)
    if fmx_pano_limit:
        found["fmx_pano_frequency_limitations"] = fmx_pano_limit
    fmx_pano = _metlife_fmx_pano_frequency(page_word_lists)
    if fmx_pano:
        found["fmx_pano_frequency"] = fmx_pano
    fmx_shared = _metlife_fmx_pano_shared_freq(page_word_lists)
    if fmx_shared:
        found["fmx_pano_shared_freq"] = fmx_shared
    pas_d0220 = _metlife_pas_d0220(page_word_lists)
    if pas_d0220:
        found["pas_d0220"] = pas_d0220
    pas_limit = _metlife_pas_d0220_limitations(page_word_lists)
    if pas_limit:
        found["pas_d0220_limitations"] = pas_limit
    bitewings_limit = _metlife_bitewings_limitations(page_word_lists)
    if bitewings_limit:
        found["bitewings_d0274_limitations"] = bitewings_limit
    bitewings = _metlife_bitewings(page_word_lists)
    if bitewings:
        found["bitewings_d0274"] = bitewings
    prophy = _metlife_prophy(page_word_lists)
    if prophy:
        found["prophy_coverage"] = prophy
    prophy_limit = _metlife_prophy_limitations(page_word_lists)
    if prophy_limit:
        found["prophy_limitations"] = prophy_limit
    fluoride_limit = _metlife_fluoride_limitations(page_word_lists)
    if fluoride_limit:
        found["fluoride_d1206_limitations"] = fluoride_limit
    fluoride = _metlife_fluoride(page_word_lists)
    if fluoride:
        found["fluoride_d1206"] = fluoride
    fluoride_age = _metlife_fluoride_age_limit(page_word_lists)
    if fluoride_age:
        found["age_limit_fluoride"] = fluoride_age
    sealants = _metlife_sealants(page_word_lists)
    if sealants:
        found["sealants_d1351"] = sealants
    sealants_limit = _metlife_sealants_limitations(page_word_lists, text)
    if sealants_limit:
        found["sealants_limitations"] = sealants_limit
    sealants_age = _metlife_sealants_age_limit(page_word_lists)
    if sealants_age:
        found["age_limit_sealants"] = sealants_age
    perm_molars = _metlife_perm_molars_only(page_word_lists, text)
    if perm_molars:
        found["perm_molars_only"] = perm_molars
    posterior = _metlife_posterior_composite(page_word_lists)
    if posterior:
        found["posterior_composite_d2391"] = posterior
    posterior_limit = _metlife_posterior_composite_limitations(page_word_lists)
    if posterior_limit:
        found["posterior_composite_d2391_limitations"] = posterior_limit
    endo_limit = _metlife_endo_d3310_limitations(page_word_lists)
    if endo_limit:
        found["endo_d3310_limitations"] = endo_limit
    endo_d3310 = _metlife_endo_d3310(page_word_lists)
    if endo_d3310:
        found["endo_d3310"] = endo_d3310
    simple_extraction = _metlife_simple_extraction(page_word_lists)
    if simple_extraction:
        found["simple_extraction_d7140"] = simple_extraction
    simple_extraction_limit = _metlife_simple_extraction_limitations(page_word_lists)
    if simple_extraction_limit:
        found["simple_extraction_d7140_limitations"] = simple_extraction_limit
    surgical_limit = _metlife_surgical_extraction_limitations(page_word_lists)
    if surgical_limit:
        found["surgical_extraction_d7210_limitations"] = surgical_limit
    surgical = _metlife_surgical_extraction(page_word_lists)
    if surgical:
        found["surgical_extraction_d7210"] = surgical
    bone_graft = _metlife_bone_graft(page_word_lists)
    if bone_graft:
        found["bone_graft_d7953"] = bone_graft
    bone_graft_limit = _metlife_bone_graft_limitations(page_word_lists)
    if bone_graft_limit:
        found["bone_graft_d7953_limitations"] = bone_graft_limit
    perio_maint_limit = _metlife_perio_maint_limitations(page_word_lists)
    if perio_maint_limit:
        found["perio_maint_limitations"] = perio_maint_limit
    perio_maint = _metlife_perio_maint(page_word_lists)
    if perio_maint:
        found["perio_maint"] = perio_maint
    srp = _metlife_srp(page_word_lists)
    if srp:
        found["srp_d4341"] = srp
    srp_limit = _metlife_srp_limitations(page_word_lists)
    if srp_limit:
        found["srp_d4341_limitations"] = srp_limit
    arestin_limit = _metlife_arestin_limitations(page_word_lists)
    if arestin_limit:
        found["arestin_d4381_limitations"] = arestin_limit
    arestin = _metlife_arestin(page_word_lists)
    if arestin:
        found["arestin_d4381"] = arestin
    fmd = _metlife_fmd(page_word_lists)
    if fmd:
        found["fmd_d4355"] = fmd
    fmd_limit = _metlife_fmd_limitations(page_word_lists)
    if fmd_limit:
        found["fmd_d4355_limitations"] = fmd_limit
    crown = _metlife_crown(page_word_lists)
    if crown:
        found["crown_d2740"] = crown
    crown_limit = _metlife_crown_limitations(page_word_lists)
    if crown_limit:
        found["crown_d2740_limitations"] = crown_limit
    buildup_limit = _metlife_buildup_limitations(page_word_lists)
    if buildup_limit:
        found["buildup_d2950_limitations"] = buildup_limit
    buildup = _metlife_buildup(page_word_lists)
    if buildup:
        found["buildup_d2950"] = buildup
    denture = _metlife_denture(page_word_lists)
    if denture:
        found["denture_d5110"] = denture
    denture_limit = _metlife_denture_limitations(page_word_lists)
    if denture_limit:
        found["denture_d5110_limitations"] = denture_limit
    implant_limit = _metlife_implant_limitations(page_word_lists)
    if implant_limit:
        found["implant_d6010_limitations"] = implant_limit
    implant = _metlife_implant(page_word_lists)
    if implant:
        found["implant_d6010"] = implant
    abutment = _metlife_abutment(page_word_lists)
    if abutment:
        found["abutment_d6057"] = abutment
    abutment_limit = _metlife_abutment_limitations(page_word_lists)
    if abutment_limit:
        found["abutment_d6057_limitations"] = abutment_limit
    implant_crown_limit = _metlife_implant_crown_limitations(page_word_lists)
    if implant_crown_limit:
        found["implant_crown_d6058_limitations"] = implant_crown_limit
    implant_crown = _metlife_implant_crown(page_word_lists)
    if implant_crown:
        found["implant_crown_d6058"] = implant_crown
    palliative = _metlife_palliative(page_word_lists)
    if palliative:
        found["palliative_d9110"] = palliative
    palliative_limit = _metlife_palliative_limitations(page_word_lists)
    if palliative_limit:
        found["palliative_d9110_limitations"] = palliative_limit
    sedation_limit = _metlife_sedation_limitations(page_word_lists)
    if sedation_limit:
        found["sedation_d9223_limitations"] = sedation_limit
    sedation = _metlife_sedation(page_word_lists)
    if sedation:
        found["sedation_d9223"] = sedation
    nitrous = _metlife_nitrous(page_word_lists)
    if nitrous:
        found["nitrous_d9230"] = nitrous
    nitrous_limit = _metlife_nitrous_limitations(page_word_lists)
    if nitrous_limit:
        found["nitrous_d9230_limitations"] = nitrous_limit
    nightguard_limit = _metlife_nightguard_limitations(page_word_lists)
    if nightguard_limit:
        found["nightguard_d9944_limitations"] = nightguard_limit
    nightguard = _metlife_nightguard(page_word_lists)
    if nightguard:
        found["nightguard_d9944"] = nightguard
    quads_one_day = _metlife_quads_allowed_one_day(page_word_lists)
    if quads_one_day:
        found["quads_allowed_one_day"] = quads_one_day
    annual_max = _metlife_annual_max_amount(page_word_lists)
    if annual_max:
        found["annual_max_amount"] = annual_max
    annual_remaining = _metlife_annual_max_remaining(page_word_lists)
    if annual_remaining:
        found["annual_max_remaining"] = annual_remaining
    ortho_lifetime = _metlife_ortho_lifetime_max(page_word_lists)
    if ortho_lifetime:
        found["ortho_lifetime_max"] = ortho_lifetime
    ortho_ltm_remaining = _metlife_ortho_ltm_remaining(page_word_lists)
    if ortho_ltm_remaining:
        found["ortho_ltm_remaining"] = ortho_ltm_remaining
    max_applies = _metlife_max_applies_to_preventative(page_word_lists)
    if max_applies:
        found["preventative_subject_to_annual_max"] = max_applies
    network = _metlife_network(page_word_lists)
    for key, reader in (
        ("preventative", _metlife_preventative),
        ("basic", _metlife_basic),
        ("major", _metlife_major),
        ("endo", _metlife_endo),
        ("perio", _metlife_perio),
        ("oral_surgery", _metlife_oral_surgery),
    ):
        value = reader(page_word_lists, network) or _metlife_ada_benefit_level(
            page_word_lists, METLIFE_CATEGORY_FALLBACK_CODES[key]
        )
        if value:
            found[key] = value
    ada_ortho, ada_ortho_deductible = _metlife_ada_ortho_row(text)
    orthodontics = _metlife_orthodontics(page_word_lists, network) or ada_ortho
    if orthodontics:
        found["orthodontics_coverage"] = orthodontics
    ortho_deductible = (
        _metlife_ortho_deductible(page_word_lists, network) or ada_ortho_deductible
    )
    if ortho_deductible:
        found["ortho_deductible"] = ortho_deductible
    ortho_age = _metlife_ortho_age_limits(page_word_lists)
    if ortho_age:
        found["ortho_age_limits"] = ortho_age
    individual_deductible = _metlife_individual_deductible(page_word_lists)
    if individual_deductible:
        found["individual_deductible"] = individual_deductible
    individual_remaining = _metlife_individual_deductible_remaining(page_word_lists)
    if individual_remaining:
        found["individual_deductible_met"] = individual_remaining
    family_deductible = _metlife_family_deductible(page_word_lists)
    if family_deductible:
        found["family_deductible"] = family_deductible
    family_remaining = _metlife_family_deductible_remaining(page_word_lists)
    if family_remaining:
        found["family_deductible_met"] = family_remaining
    applies = _metlife_deductible_applies_to(page_word_lists)
    if applies:
        found["deductible_applies_to"] = applies
    _metlife_fill_plan_without(text, found)
    return text, found


def extract_text_from_pdf_bytes(pdf_bytes):
    text, _words, _pages = _read_pdf_text_and_words(pdf_bytes)
    return text


def extract_fields_from_pdf_bytes(pdf_bytes):
    text, words, page_word_lists = _read_pdf_text_and_words(pdf_bytes)
    found = extract_fields_from_text(text)
    if not found.get("plan_id"):
        plan_id = _plan_id_from_words(words)
        if plan_id:
            found["plan_id"] = plan_id
    wrapped_group_no = _group_no_wrapped_from_words(page_word_lists)
    if wrapped_group_no:
        found["group_number"] = wrapped_group_no
    if not found.get("group_number"):
        group_no = _group_no_from_words(words)
        if group_no:
            found["group_number"] = group_no
    carrier_values = _carrier_column_values(page_word_lists)
    if carrier_values.get("insurance_mailing_address"):
        found["insurance_mailing_address"] = carrier_values["insurance_mailing_address"]
    if carrier_values.get("carrier_phone"):
        found["carrier_phone"] = carrier_values["carrier_phone"]
    if carrier_values.get("pms_payer"):
        found["pms_payer"] = carrier_values["pms_payer"]
        found["_denticon_carrier_payer"] = carrier_values["pms_payer"]
    if not found.get("group_name"):
        group_name = _group_name_from_employer(page_word_lists)
        if group_name:
            found["group_name"] = group_name
    if not found.get("calendar_or_fiscal_year"):
        anniversary = _anniversary_from_words(page_word_lists)
        if anniversary:
            found["calendar_or_fiscal_year"] = anniversary
    if not found.get("annual_max_amount"):
        maximum = _plan_maximum_from_words(page_word_lists)
        if maximum:
            found["annual_max_amount"] = maximum
    if not found.get("individual_deductible"):
        deductible = _plan_deductible_from_words(page_word_lists)
        if deductible:
            found["individual_deductible"] = deductible
    if not found.get("family_deductible"):
        family_deductible = _plan_deductible_from_words(
            page_word_lists, column="family"
        )
        if family_deductible:
            found["family_deductible"] = family_deductible
    if not found.get("ortho_lifetime_max"):
        ortho_lifetime_max = _plan_ortho_maximum_from_words(page_word_lists)
        if ortho_lifetime_max:
            found["ortho_lifetime_max"] = ortho_lifetime_max
    if not found.get("deductible_applies_to"):
        applies = _deductible_applies_note(page_word_lists)
        if applies:
            found["deductible_applies_to"] = applies
    if not found.get("preventative_subject_to_annual_max"):
        max_applies = _max_applies_preventative_note(page_word_lists)
        if max_applies:
            found["preventative_subject_to_annual_max"] = max_applies
    if not found.get("preventative"):
        preventative = _coverage_percent_for_category(page_word_lists, "Diagnostic")
        if preventative:
            found["preventative"] = preventative
    if not found.get("basic"):
        basic = _coverage_percent_for_category(page_word_lists, "Restorative")
        if basic:
            found["basic"] = basic
    if not found.get("major"):
        major = _coverage_percent_for_category(
            page_word_lists, "Prosth, Removable: Dentures/Partials"
        )
        if major:
            found["major"] = major
    if not found.get("endo"):
        endo = _coverage_percent_for_category(page_word_lists, "Endodontics")
        if endo:
            found["endo"] = endo
    if not found.get("perio"):
        perio = _coverage_percent_for_category(page_word_lists, "Periodontics")
        if perio:
            found["perio"] = perio
    if not found.get("oral_surgery"):
        oral_surgery = _coverage_percent_for_category(
            page_word_lists, "Oral Surgery: Simple"
        )
        if oral_surgery:
            found["oral_surgery"] = oral_surgery
    if not found.get("periodic_exams"):
        periodic_exams = _coverage_percent_for_category(
            page_word_lists, "Diagnostic"
        )
        if periodic_exams:
            found["periodic_exams"] = periodic_exams
    if not found.get("periodic_exams_limitations"):
        periodic_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Diagnostic")
        )
        if periodic_limit:
            found["periodic_exams_limitations"] = periodic_limit
    if not found.get("limited_exams"):
        limited_exams = _coverage_percent_for_category(
            page_word_lists, "Diagnostic: Limited Exam"
        )
        if limited_exams:
            found["limited_exams"] = limited_exams
    if not found.get("fmx_pano_frequency"):
        fmx_pano_frequency = _coverage_percent_for_category(
            page_word_lists, "Diagnostic: Xray - FMX/Pano"
        )
        if fmx_pano_frequency:
            found["fmx_pano_frequency"] = fmx_pano_frequency
    if not found.get("fmx_pano_frequency_limitations"):
        fmx_pano_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Diagnostic: Xray - FMX/Pano"
            )
        )
        if fmx_pano_limit:
            found["fmx_pano_frequency_limitations"] = fmx_pano_limit
    if not found.get("pas_d0220"):
        pas_d0220 = _coverage_percent_for_category(
            page_word_lists, "Diagnostic: Xray - PA"
        )
        if pas_d0220:
            found["pas_d0220"] = pas_d0220
    if not found.get("pas_d0220_limitations"):
        pas_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Diagnostic: Xray - PA"
            )
        )
        if pas_limit:
            found["pas_d0220_limitations"] = pas_limit
    if not found.get("bitewings_d0274"):
        bitewings_d0274 = _coverage_percent_for_category(
            page_word_lists, "Diagnostic: Xray - BWX"
        )
        if bitewings_d0274:
            found["bitewings_d0274"] = bitewings_d0274
    if not found.get("bitewings_d0274_limitations"):
        bitewings_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Diagnostic: Xray - BWX"
            )
        )
        if bitewings_limit:
            found["bitewings_d0274_limitations"] = bitewings_limit
    if not found.get("prophy_coverage"):
        prophy_coverage = _coverage_percent_for_category(
            page_word_lists, "Preventive"
        )
        if prophy_coverage:
            found["prophy_coverage"] = prophy_coverage
    if not found.get("fluoride_d1206"):
        fluoride_d1206 = _coverage_percent_for_category(
            page_word_lists, "Preventive: Fluoride"
        )
        if fluoride_d1206:
            found["fluoride_d1206"] = fluoride_d1206
    if not found.get("sealants_d1351"):
        sealants_d1351 = _coverage_percent_for_category(
            page_word_lists, "Preventive: Sealant"
        )
        if sealants_d1351:
            found["sealants_d1351"] = sealants_d1351
    if not found.get("sealants_limitations"):
        raw_sealants_limit = _frequency_limitation_for_category(
            page_word_lists, "Preventive: Sealant"
        )
        sealants_limit = _limitation_text_for_form(raw_sealants_limit)
        if not sealants_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_sealants_limit):
            sealants_limit = _sealants_benefit_plan_note(page_word_lists)
        if sealants_limit:
            found["sealants_limitations"] = sealants_limit
    if not found.get("age_limit_fluoride"):
        age_limit_fluoride = _age_limitation_max_for_category(
            page_word_lists, "Preventive: Fluoride"
        )
        if age_limit_fluoride:
            found["age_limit_fluoride"] = _age_limit_with_coverage(
                age_limit_fluoride, found.get("fluoride_d1206")
            )
    if not found.get("age_limit_sealants"):
        age_limit_sealants = _age_limitation_max_for_category(
            page_word_lists, "Preventive: Sealant"
        )
        if age_limit_sealants:
            found["age_limit_sealants"] = _age_limit_with_coverage(
                age_limit_sealants, found.get("sealants_d1351")
            )
    if not found.get("prophy_limitations"):
        prophy_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Preventive")
        )
        if prophy_limit:
            found["prophy_limitations"] = prophy_limit
    if not found.get("posterior_composite_d2391"):
        posterior_composite = _coverage_percent_for_category(
            page_word_lists, "Restorative"
        )
        if posterior_composite:
            found["posterior_composite_d2391"] = posterior_composite
    if not found.get("posterior_composite_d2391_limitations"):
        composite_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Restorative")
        )
        if composite_limit:
            found["posterior_composite_d2391_limitations"] = composite_limit
    if not found.get("crown_d2740"):
        crown_d2740 = _coverage_percent_for_category(
            page_word_lists, "Restorative: Crowns"
        )
        if crown_d2740:
            found["crown_d2740"] = crown_d2740
    if not found.get("crown_d2740_limitations"):
        crown_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Restorative: Crowns"
            )
        )
        if crown_limit:
            found["crown_d2740_limitations"] = crown_limit
    if not found.get("buildup_d2950_limitations"):
        buildup_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Restorative: Buildups"
            )
        )
        if buildup_limit:
            found["buildup_d2950_limitations"] = buildup_limit
    if not found.get("buildup_d2950"):
        buildup_d2950 = _coverage_percent_for_category(
            page_word_lists, "Restorative: Buildups"
        )
        if buildup_d2950:
            found["buildup_d2950"] = buildup_d2950
    if not found.get("endo_d3310"):
        endo_d3310 = _coverage_percent_for_category(
            page_word_lists, "Endodontics"
        )
        if endo_d3310:
            found["endo_d3310"] = endo_d3310
    if not found.get("endo_d3310_limitations"):
        endo_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Endodontics")
        )
        if endo_limit:
            found["endo_d3310_limitations"] = endo_limit
    if not found.get("perio_maint_limitations"):
        raw_perio_maint_limit = _frequency_limitation_for_category(
            page_word_lists, "Periodontics: Perio Maintenance"
        )
        perio_maint_limit = _limitation_text_for_form(raw_perio_maint_limit)
        if not perio_maint_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_perio_maint_limit):
            perio_maint_limit = _perio_maint_benefit_plan_note(page_word_lists)
        if perio_maint_limit:
            found["perio_maint_limitations"] = perio_maint_limit
    if not found.get("perio_maint"):
        perio_maint = _coverage_percent_for_category(
            page_word_lists, "Periodontics: Perio Maintenance"
        )
        if perio_maint:
            found["perio_maint"] = perio_maint
    if not found.get("srp_d4341"):
        srp_d4341 = _coverage_percent_for_category(page_word_lists, "Periodontics")
        if srp_d4341:
            found["srp_d4341"] = srp_d4341
    if not found.get("srp_d4341_limitations"):
        srp_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Periodontics")
        )
        if srp_limit:
            found["srp_d4341_limitations"] = srp_limit
    if not found.get("arestin_d4381_limitations"):
        raw_arestin_limit = _frequency_limitation_for_category(
            page_word_lists, "Periodontics: Arestin"
        )
        arestin_limit = _limitation_text_for_form(raw_arestin_limit)
        if not arestin_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_arestin_limit):
            arestin_limit = _arestin_benefit_plan_note(page_word_lists)
        if arestin_limit:
            found["arestin_d4381_limitations"] = arestin_limit
    if not found.get("arestin_d4381"):
        arestin_d4381 = _coverage_percent_for_category(
            page_word_lists, "Periodontics: Arestin"
        )
        if arestin_d4381:
            found["arestin_d4381"] = arestin_d4381
    if not found.get("fmd_d4355"):
        fmd_d4355 = _coverage_percent_for_category(
            page_word_lists, "Periodontics: Debridement"
        )
        if fmd_d4355:
            found["fmd_d4355"] = fmd_d4355
    if not found.get("fmd_d4355_limitations"):
        fmd_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Periodontics: Debridement"
            )
        )
        if fmd_limit:
            found["fmd_d4355_limitations"] = fmd_limit
    if not found.get("denture_d5110_limitations"):
        denture_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Prosth, Removable: Dentures/Partials"
            )
        )
        if denture_limit:
            found["denture_d5110_limitations"] = denture_limit
    if not found.get("denture_d5110"):
        denture_d5110 = _coverage_percent_for_category(
            page_word_lists, "Prosth, Removable: Dentures/Partials"
        )
        if denture_d5110:
            found["denture_d5110"] = denture_d5110
    if not found.get("implant_d6010"):
        implant_d6010 = _coverage_percent_for_category(page_word_lists, "Implant")
        if implant_d6010:
            found["implant_d6010"] = implant_d6010
    if not found.get("implant_d6010_limitations"):
        implant_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Implant")
        )
        if implant_limit:
            found["implant_d6010_limitations"] = implant_limit
    if not found.get("abutment_d6057_limitations"):
        abutment_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Implant: Abutment")
        )
        if abutment_limit:
            found["abutment_d6057_limitations"] = abutment_limit
    if not found.get("abutment_d6057"):
        abutment_d6057 = _coverage_percent_for_category(
            page_word_lists, "Implant: Abutment"
        )
        if abutment_d6057:
            found["abutment_d6057"] = abutment_d6057
    if not found.get("implant_crown_d6058"):
        implant_crown_d6058 = _coverage_percent_for_category(
            page_word_lists, "Implant: Crown"
        )
        if implant_crown_d6058:
            found["implant_crown_d6058"] = implant_crown_d6058
    if not found.get("implant_crown_d6058_limitations"):
        implant_crown_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Implant: Crown")
        )
        if implant_crown_limit:
            found["implant_crown_d6058_limitations"] = implant_crown_limit
    if not found.get("simple_extraction_d7140_limitations"):
        simple_extraction_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Oral Surgery: Simple"
            )
        )
        if simple_extraction_limit:
            found["simple_extraction_d7140_limitations"] = simple_extraction_limit
    if not found.get("simple_extraction_d7140"):
        simple_extraction_d7140 = _coverage_percent_for_category(
            page_word_lists, "Oral Surgery: Simple"
        )
        if simple_extraction_d7140:
            found["simple_extraction_d7140"] = simple_extraction_d7140
    if not found.get("surgical_extraction_d7210"):
        surgical_extraction_d7210 = _coverage_percent_for_category(
            page_word_lists, "Oral Surgery: Surgical"
        )
        if surgical_extraction_d7210:
            found["surgical_extraction_d7210"] = surgical_extraction_d7210
    if not found.get("surgical_extraction_d7210_limitations"):
        surgical_extraction_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Oral Surgery: Surgical"
            )
        )
        if surgical_extraction_limit:
            found["surgical_extraction_d7210_limitations"] = (
                surgical_extraction_limit
            )
    graft_note = _bone_graft_note(page_word_lists)
    graft_frequency = _procedure_code_frequency(page_word_lists, "D7953")
    graft_limit = _limitation_text_for_form(graft_frequency) if graft_frequency else ""
    if graft_note:
        if not found.get("bone_graft_d7953_limitations"):
            found["bone_graft_d7953_limitations"] = graft_note
        found["bone_graft_d7953_source"] = "note"
    elif graft_limit:
        if not found.get("bone_graft_d7953_limitations"):
            found["bone_graft_d7953_limitations"] = graft_limit
        found["bone_graft_d7953_source"] = "columns"
    else:
        found["bone_graft_d7953_source"] = ""
    graft_coverage = _procedure_code_coverage(page_word_lists, "D7953")
    if graft_coverage and not found.get("bone_graft_d7953"):
        found["bone_graft_d7953"] = graft_coverage
    if not found.get("palliative_d9110"):
        palliative_d9110 = _coverage_percent_for_category(page_word_lists, "Adjunct")
        if palliative_d9110:
            found["palliative_d9110"] = palliative_d9110
    if not found.get("palliative_d9110_limitations"):
        palliative_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(page_word_lists, "Adjunct")
        )
        if palliative_limit:
            found["palliative_d9110_limitations"] = palliative_limit
    if not found.get("sedation_d9223_limitations"):
        sedation_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Adjunct: Sedation"
            )
        )
        if sedation_limit:
            found["sedation_d9223_limitations"] = sedation_limit
    if not found.get("sedation_d9223"):
        sedation_d9223 = _coverage_percent_for_category(
            page_word_lists, "Adjunct: Sedation"
        )
        if sedation_d9223:
            found["sedation_d9223"] = sedation_d9223
    if not found.get("nitrous_d9230"):
        nitrous_d9230 = _coverage_percent_for_category(
            page_word_lists, "Adjunct: Conscious Sedation"
        )
        if nitrous_d9230:
            found["nitrous_d9230"] = nitrous_d9230
    if not found.get("nitrous_d9230_limitations"):
        raw_nitrous_limit = _frequency_limitation_for_category(
            page_word_lists, "Adjunct: Conscious Sedation"
        )
        nitrous_limit = _limitation_text_for_form(raw_nitrous_limit)
        if not nitrous_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_nitrous_limit):
            nitrous_limit = _nitrous_benefit_plan_note(page_word_lists)
        if nitrous_limit:
            found["nitrous_d9230_limitations"] = nitrous_limit
    if not found.get("nightguard_d9944_limitations"):
        raw_nightguard_limit = _frequency_limitation_for_category(
            page_word_lists, "Adjunct: Nightguards"
        )
        nightguard_limit = _limitation_text_for_form(raw_nightguard_limit)
        if not nightguard_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_nightguard_limit):
            nightguard_limit = _nightguard_benefit_plan_note(page_word_lists)
        if nightguard_limit:
            found["nightguard_d9944_limitations"] = nightguard_limit
    if not found.get("nightguard_d9944"):
        nightguard_d9944 = _coverage_percent_for_category(
            page_word_lists, "Adjunct: Nightguards"
        )
        if nightguard_d9944:
            found["nightguard_d9944"] = nightguard_d9944
    if not found.get("orthodontics_coverage"):
        orthodontics_coverage = _coverage_percent_for_category(
            page_word_lists, "Orthodontics"
        )
        if orthodontics_coverage:
            found["orthodontics_coverage"] = orthodontics_coverage
    if not found.get("ortho_age_limits"):
        ortho_age_limits = _age_limitation_max_for_category(
            page_word_lists, "Orthodontics"
        )
        if ortho_age_limits:
            found["ortho_age_limits"] = _display_age_limit(ortho_age_limits)
    if not found.get("ortho_deductible"):
        ortho_deductible = _ortho_deductible_text(page_word_lists)
        if ortho_deductible:
            found["ortho_deductible"] = ortho_deductible
    if not found.get("fluoride_d1206_limitations"):
        raw_fluoride_limit = _frequency_limitation_for_category(
            page_word_lists, "Preventive: Fluoride"
        )
        fluoride_limit = _limitation_text_for_form(raw_fluoride_limit)
        if not fluoride_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_fluoride_limit):
            fluoride_limit = _fluoride_benefit_plan_note(page_word_lists)
        if fluoride_limit:
            found["fluoride_d1206_limitations"] = fluoride_limit
    if not found.get("limited_exams_limitations"):
        raw_limited_limit = _frequency_limitation_for_category(
            page_word_lists, "Diagnostic: Limited Exam"
        )
        limited_limit = _limitation_text_for_form(raw_limited_limit)
        if not limited_limit and _SEE_PLAN_NOTES_RE.fullmatch(raw_limited_limit):
            limited_limit = _exams_benefit_plan_note(page_word_lists)
        if limited_limit:
            found["limited_exams_limitations"] = limited_limit
    if not found.get("waiting_periods"):
        waiting_periods = _waiting_period_applies_note(page_word_lists)
        if waiting_periods:
            found["waiting_periods"] = waiting_periods
    if not found.get("perm_molars_only"):
        perm_molars = _perm_molars_note(page_word_lists)
        if perm_molars:
            found["perm_molars_only"] = perm_molars
    if not found.get("downgrades_posterior_composites"):
        fillings_downgrade = _fillings_downgrade_note(page_word_lists)
        if fillings_downgrade:
            found["downgrades_posterior_composites"] = fillings_downgrade
    if not found.get("quads_allowed_one_day"):
        quads_one_day = _quads_one_day_note(page_word_lists)
        if quads_one_day:
            found["quads_allowed_one_day"] = quads_one_day
    if not found.get("frequency_d4910_d1110"):
        d4910_combined = _d4910_combined_note(page_word_lists)
        if d4910_combined:
            found["frequency_d4910_d1110"] = d4910_combined
    if not found.get("paid_at_prep_or_seat"):
        prep_or_seat = _prep_or_seat_note(page_word_lists)
        if prep_or_seat:
            found["paid_at_prep_or_seat"] = prep_or_seat
    for key in _COVERAGE_PERCENT_KEYS:
        if found.get(key):
            found[key] = _display_coverage(found[key])
    if _orthodontics_not_covered(found.get("orthodontics_coverage")):
        for key in _ORTHO_DETAIL_KEYS:
            found[key] = "Not Covered"
    found["_plan_notes"] = plan_note_form_fields(page_word_lists)
    return text, found


def fill_missing_fields(current_values, extracted_values):
    filled = {}
    updates = {}
    for key, _label in _FILL_FIELDS:
        current = str((current_values or {}).get(key) or "").strip()
        extracted = str((extracted_values or {}).get(key) or "").strip()
        if key in DATE_FIELD_KEYS:
            current = _format_mmddyyyy(current)
            extracted = _format_mmddyyyy(extracted)
        if _SEE_PLAN_NOTES_RE.fullmatch(current):
            current = ""
        if _SEE_PLAN_NOTES_RE.fullmatch(extracted):
            extracted = ""
        if current:
            filled[key] = current
        elif extracted and (
            key in {"exam", "prophy", "bitewings", "fluoride", "pano_fmx"}
            or key not in HISTORY_MANUAL_FIELD_KEYS
        ):
            filled[key] = extracted
            updates[key] = extracted
        else:
            filled[key] = ""
    member_id = str(
        (extracted_values or {}).get("_override_pms_subscriber_id") or ""
    ).strip()
    if member_id:
        if filled.get("pms_subscriber_id") != member_id:
            updates["pms_subscriber_id"] = member_id
        filled["pms_subscriber_id"] = member_id
    pdf_payer = str((extracted_values or {}).get("_denticon_carrier_payer") or "").strip()
    if pdf_payer:
        if filled.get("pms_payer") != pdf_payer:
            updates["pms_payer"] = pdf_payer
        filled["pms_payer"] = pdf_payer
    phone = str((extracted_values or {}).get("carrier_phone") or "").strip()
    payer = str(filled.get("pms_payer") or "").strip()
    if phone and not str(filled.get("insurance_company_phone") or "").strip():
        combined = f"{payer}, {phone}" if payer else phone
        filled["insurance_company_phone"] = combined
        updates["insurance_company_phone"] = combined
    if extracted_values is not None and "bone_graft_d7953_source" in extracted_values:
        source = str(extracted_values.get("bone_graft_d7953_source") or "").strip().lower()
        filled["bone_graft_d7953_source"] = source if source in {"note", "columns"} else ""
    if _orthodontics_not_covered((extracted_values or {}).get("orthodontics_coverage")):
        for key in _ORTHO_DETAIL_KEYS:
            if filled.get(key) != "Not Covered":
                updates[key] = "Not Covered"
            filled[key] = "Not Covered"
    return filled, updates


def updated_field_labels(updates):
    keys = set(updates or {})
    return [
        label
        for key, label in _FILL_FIELDS
        if key in keys
    ]


def missing_required_fields(values):
    return [
        label
        for key, label in FORM_FIELDS
        if not str((values or {}).get(key) or "").strip()
    ]


def ev_required_field_keys(source=""):
    """EV inputs that must be filled for the selected PDF source."""
    if source == PDF_SOURCE_DD_INS:
        return DD_INS_EV_FORM_FIELD_KEYS
    if source == PDF_SOURCE_DD_TOOLKIT:
        return DD_TOOLKIT_EV_FORM_FIELD_KEYS
    if source == PDF_SOURCE_METLIFE:
        return tuple(key for key in EV_FORM_FIELD_KEYS if key != "plan_id")
    mapping = mapped_pdf_source(source)
    if mapping:
        return mapped_ev_field_keys(mapping)
    return EV_FORM_FIELD_KEYS


def missing_ev_fields(values, source=""):
    """Labels for one-page EV inputs that are still blank.

    MetLife and DD INS do not require Plan ID.
    """
    labels = dict(FORM_FIELDS + OPTIONAL_FORM_FIELDS)
    values = values or {}
    return [
        labels.get(key, key)
        for key in ev_required_field_keys(source)
        if not str(values.get(key) or "").strip()
    ]


def _join_csv_parts(*parts):
    cleaned = [str(part or "").strip() for part in parts if str(part or "").strip()]
    return ", ".join(cleaned)


def _location_doctor_value(location, provider):
    location = str(location or "").strip()
    provider = str(provider or "").strip()
    if location and provider:
        return f"{location}/ {provider}"
    return location or provider


def _manual_keys(values):
    """Field keys typed on the form.

    History values filled from a PDF stay regular. A value typed into a
    History field is bold. Verified By and Date Verified stay typed.
    """
    raw = (values or {}).get("_manual_fields") or []
    if isinstance(raw, str):
        raw = [raw]
    keys = set()
    if isinstance(raw, (list, tuple, set)):
        keys = {str(item).strip() for item in raw if str(item).strip()}
    keys.update(
        key
        for key in HISTORY_MANUAL_FIELD_KEYS
        if key not in HISTORY_PDF_FIELD_KEYS
    )
    return keys


# Note printed below the output table, per PDF source.
OUTPUT_PDF_SOURCE_NOTES = {
    PDF_SOURCE_DD_TOOLKIT: (
        "Note: This carrier does not provide information on call to TPA caller."
    ),
}


def build_output_pdf_bytes(values, variant="bv", source=""):
    """Build bordered Imagen form PDF (label + value / Percentage + Limitations).

    variant "ev" stops after Ortho LTM Remaining and then adds Verified By
    and Date Verified. source "dd_toolkit" adds the carrier note below the
    table.
    """
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

    values = values or {}
    manual = _manual_keys(values)
    ev = str(variant or "bv").lower() == "ev"
    buffer = io.BytesIO()
    # EV ends at Date Verified and has to stay on one page.
    vertical_margin = 0.02 * inch if ev else 0.4 * inch
    doc = SimpleDocTemplate(
        buffer,
        pagesize=letter,
        leftMargin=0.45 * inch,
        rightMargin=0.45 * inch,
        topMargin=vertical_margin,
        bottomMargin=vertical_margin,
    )

    header_bg = colors.HexColor("#60caf3")
    border = colors.HexColor("#333333")
    last_col = 2  # label | Percentage | Limitations
    cell_style = ParagraphStyle(
        "ImagenCell",
        fontName="Helvetica",
        fontSize=8,
        leading=9,
        textColor=colors.HexColor("#222222"),
    )
    bold_style = ParagraphStyle(
        "ImagenCellBold",
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=9,
        textColor=colors.HexColor("#222222"),
    )
    header_style = ParagraphStyle(
        "ImagenHeader",
        fontName="Helvetica-Bold",
        fontSize=9,
        leading=11,
        alignment=1,  # center
        textColor=colors.white,
    )
    subheader_style = ParagraphStyle(
        "ImagenSubHeader",
        fontName="Helvetica-Bold",
        fontSize=8,
        leading=9,
        alignment=1,
        textColor=colors.white,
    )

    def cell(text, bold=False):
        safe = str(text or "").replace("&", "&amp;").replace("<", "&lt;")
        return Paragraph(safe, bold_style if bold else cell_style)

    def value_cell(key):
        text = v(key)
        return cell(text, bold=bool(text) and key in manual)

    def mixed_cell(parts):
        chunks = []
        for text, bold in parts:
            text = str(text or "")
            if not text:
                continue
            safe = text.replace("&", "&amp;").replace("<", "&lt;")
            if bold:
                chunks.append(f'<font name="Helvetica-Bold">{safe}</font>')
            else:
                chunks.append(safe)
        return Paragraph("".join(chunks), cell_style)

    def csv_cell(items):
        parts = []
        for text, key in items:
            text = str(text or "").strip()
            if not text:
                continue
            if parts:
                parts.append((", ", False))
            parts.append((text, key in manual))
        return mixed_cell(parts)

    def location_cell():
        location = str(values.get("location") or "").strip()
        provider = str(values.get("provider_name") or "").strip()
        parts = []
        if location:
            parts.append((location, "location" in manual))
        if location and provider:
            parts.append(("/ ", False))
        if provider:
            parts.append((provider, "provider_name" in manual))
        return mixed_cell(parts)

    def section_header(title):
        # 3 cells so Table stays consistent; SPAN covers all columns.
        return [Paragraph(title, header_style), "", ""]

    def label_value_row(label, value="", key=None):
        # Value spans Percentage + Limitations columns for earlier sections.
        if key:
            shown = value_cell(key)
        elif isinstance(value, Paragraph):
            shown = value
        else:
            shown = cell(value)
        return [cell(label), shown, ""]

    def v(key):
        if key in _ORTHO_DETAIL_KEYS and _orthodontics_not_covered(
            values.get("orthodontics_coverage")
        ):
            return "Not Covered"
        text = str(values.get(key) or "").strip()
        if key in DATE_FIELD_KEYS:
            return _format_mmddyyyy(text)
        if key == "age_limit_fluoride":
            return _age_limit_with_coverage(text, values.get("fluoride_d1206"))
        if key == "age_limit_sealants":
            return _age_limit_with_coverage(text, values.get("sealants_d1351"))
        if key == "ortho_age_limits":
            return _display_age_limit(text)
        if key in _COVERAGE_PERCENT_KEYS:
            return _display_coverage(text)
        return text

    def percent(value):
        text = str(value or "").strip()
        # "-" marks a code with no percentage in the PDF (DD INS); no "%".
        if not text or text in {"Not Covered", "-"} or text.endswith("%"):
            return text
        return f"{text}%"

    def pct(key):
        text = percent(v(key))
        return cell(text, bold=bool(text) and key in manual)

    personal_rows = [
        section_header("Personal Information"),
        label_value_row("Location Name/ Doctor Name", location_cell()),
        label_value_row("Appointment Date", key="appointment_date"),
        label_value_row(
            "Patient name, DOB",
            csv_cell([
                (values.get("patient_name"), "patient_name"),
                (v("patient_dob"), "patient_dob"),
            ]),
        ),
        label_value_row(
            "Subscriber Name, DOB",
            csv_cell([
                (values.get("subscriber_name"), "subscriber_name"),
                (v("subscriber_dob"), "subscriber_dob"),
            ]),
        ),
        label_value_row("Subscriber ID #", key="pms_subscriber_id"),
        label_value_row("Patient ID #", key="pms_patient_id"),
        label_value_row(
            "Insurance Company/Phone #",
            value_cell("insurance_company_phone")
            if str(values.get("insurance_company_phone") or "").strip()
            else value_cell("pms_payer"),
        ),
        label_value_row("Insurance Mailing Address", key="insurance_mailing_address"),
        label_value_row("Payer ID #", key="payer_id"),
        label_value_row("Plan ID", key="plan_id"),
        label_value_row("Group Name", key="group_name"),
        label_value_row("Group Number", key="group_number"),
        label_value_row("Provider Network Status", key="provider_network_status"),
    ]
    if not ev:
        personal_rows.append(
            label_value_row("Coordination of Benefits", key="coordination_of_benefits")
        )
    benefit_rows = [
        section_header("Benefit Breakdown"),
        label_value_row("Effective Date of Plan", key="effective_date_of_plan"),
        label_value_row("Calendar or Fiscal Year", key="calendar_or_fiscal_year"),
        label_value_row("Annual Max Amount", key="annual_max_amount"),
        label_value_row("Annual Max Remaining", key="annual_max_remaining"),
        label_value_row("Individual Deductible", key="individual_deductible"),
        label_value_row("Individual Deductible Remaining", key="individual_deductible_met"),
        label_value_row("Family Deductible", key="family_deductible"),
        label_value_row("Family Deductible Remaining", key="family_deductible_met"),
    ]
    if not ev:
        benefit_rows.append(
            label_value_row(
                "Deductible Applies to: Prev/Basic/Major/Ortho",
                key="deductible_applies_to",
            )
        )
    benefit_rows.append(
        label_value_row(
            "Does Max Apply to Preventative",
            key="preventative_subject_to_annual_max",
        )
    )
    coverage_rows = [
        section_header("Coverage Percentage & Limitations"),
        label_value_row("Preventative", key="preventative"),
        label_value_row("Basic", key="basic"),
        label_value_row("Major", key="major"),
        label_value_row("Endo", key="endo"),
        label_value_row("Perio", key="perio"),
        label_value_row("Oral Surgery", key="oral_surgery"),
    ]
    if not ev:
        coverage_rows.append(
            label_value_row(
                "Missing Tooth Clause? Y/N Notes",
                key="missing_tooth_clause",
            )
        )
    coverage_rows.append(
        label_value_row(
            "Waiting Periods? Y/N – Which procedures?",
            key="waiting_periods",
        )
    )
    bone_graft_from_note = (
        str(values.get("bone_graft_d7953_source") or "").strip().lower() == "note"
    )
    if bone_graft_from_note:
        bone_graft_row = [
            cell("D7953 Bone Graft"),
            value_cell("bone_graft_d7953_limitations"),
            "",
        ]
    else:
        bone_graft_row = [
            cell("D7953 Bone Graft"),
            pct("bone_graft_d7953"),
            value_cell("bone_graft_d7953_limitations"),
        ]
    frequencies_rows = [
        section_header("Frequencies, Coverage & Limitations"),
        [
            "",
            Paragraph("Percentage", subheader_style),
            Paragraph("Limitations", subheader_style),
        ],
        [
            cell("Periodic Exams (D0120)"),
            pct("periodic_exams"),
            value_cell("periodic_exams_limitations"),
        ],
        [
            cell("Limited Exams (D0140):"),
            pct("limited_exams"),
            value_cell("limited_exams_limitations"),
        ],
        [
            cell("FMX/Pano Frequency (D0210/D0330)"),
            pct("fmx_pano_frequency"),
            value_cell("fmx_pano_frequency_limitations"),
        ],
        # Merged Percentage + Limitations into one value cell
        [cell("FMX/Pano Shared freq? Yes/No"), value_cell("fmx_pano_shared_freq"), ""],
        [cell("D0220: PAs"), pct("pas_d0220"), value_cell("pas_d0220_limitations")],
        [
            cell("Bitewings (D0274)"),
            pct("bitewings_d0274"),
            value_cell("bitewings_d0274_limitations"),
        ],
        [
            cell("Prophy (D1120 or D1110)"),
            pct("prophy_coverage"),
            value_cell("prophy_limitations"),
        ],
        [
            cell("Fluoride (D1206)"),
            pct("fluoride_d1206"),
            value_cell("fluoride_d1206_limitations"),
        ],
        # Merged Percentage + Limitations into one value cell
        [cell("Age Limit on Fluoride?"), value_cell("age_limit_fluoride"), ""],
        [
            cell("Sealants (D1351)"),
            pct("sealants_d1351"),
            value_cell("sealants_limitations"),
        ],
        # Merged Percentage + Limitations into one value cell
        [cell("Age Limit on Sealants"), value_cell("age_limit_sealants"), ""],
        [cell("Perm Molars only?"), value_cell("perm_molars_only"), ""],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("D2391 Posterior Composite"),
            pct("posterior_composite_d2391"),
            value_cell("posterior_composite_d2391_limitations"),
        ],
        # Merged Percentage + Limitations into one value cell
        [
            cell("Fillings Downgrade(D2391)"),
            value_cell("downgrades_posterior_composites"),
            "",
        ],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [cell("D2740 Posterior Crown:"), pct("crown_d2740"), value_cell("crown_d2740_limitations")],
        # Merged Percentage + Limitations into one value cell
        [cell("Crowns Downgrade:"), value_cell("crowns_downgrade"), ""],
        [cell("D2950 Build Up"), pct("buildup_d2950"), value_cell("buildup_d2950_limitations")],
        # Merged Percentage + Limitations into one value cell
        [cell("Paid at Prep or Seat Date?"), value_cell("paid_at_prep_or_seat"), ""],
        [cell("Endo D3310"), pct("endo_d3310"), value_cell("endo_d3310_limitations")],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("Perio Maintenance (D4910)"),
            pct("perio_maint"),
            value_cell("perio_maint_limitations"),
        ],
        # Merged Percentage + Limitations into one value cell
        [
            cell("Frequency of D4910 combined with D1110?"),
            value_cell("frequency_d4910_d1110"),
            "",
        ],
        [
            cell("Scaling & Root Planning (D4341/D4342)"),
            pct("srp_d4341"),
            value_cell("srp_d4341_limitations"),
        ],
        # Merged Percentage + Limitations into one value cell
        [
            cell("How many quads allowed in one day?"),
            value_cell("quads_allowed_one_day"),
            "",
        ],
        [cell("D4381 Arestin"), pct("arestin_d4381"), value_cell("arestin_d4381_limitations")],
        [cell("D4355 FMD"), pct("fmd_d4355"), value_cell("fmd_d4355_limitations")],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("D5110 Denture"),
            pct("denture_d5110"),
            value_cell("denture_d5110_limitations"),
        ],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("D6010 Implant"),
            pct("implant_d6010"),
            value_cell("implant_d6010_limitations"),
        ],
        [
            cell("D6057 Abutment"),
            pct("abutment_d6057"),
            value_cell("abutment_d6057_limitations"),
        ],
        [
            cell("D6058 Implant Crown"),
            pct("implant_crown_d6058"),
            value_cell("implant_crown_d6058_limitations"),
        ],
        [
            cell("D7140 Simple Extraction"),
            pct("simple_extraction_d7140"),
            value_cell("simple_extraction_d7140_limitations"),
        ],
        [
            cell("D7210 Surgical Extraction"),
            pct("surgical_extraction_d7210"),
            value_cell("surgical_extraction_d7210_limitations"),
        ],
        bone_graft_row,
        [
            cell("D9110 Palliative"),
            pct("palliative_d9110"),
            value_cell("palliative_d9110_limitations"),
        ],
        [
            cell("D9223 Sedation"),
            pct("sedation_d9223"),
            value_cell("sedation_d9223_limitations"),
        ],
        [
            cell("D9230 Nitrous"),
            pct("nitrous_d9230"),
            value_cell("nitrous_d9230_limitations"),
        ],
        [
            cell("D9944 Occlusal Guard/Limitation"),
            pct("nightguard_d9944"),
            value_cell("nightguard_d9944_limitations"),
        ],
    ]
    orthodontics_rows = [
        section_header("Orthodontics"),
        [cell("Orthodontics"), pct("orthodontics_coverage"), value_cell("orthodontics_notes")],
        [cell("Age Limits"), value_cell("ortho_age_limits"), ""],
        [cell("Ortho Lifetime Max"), value_cell("ortho_lifetime_max"), ""],
        [cell("Ortho LTM Remaining"), value_cell("ortho_ltm_remaining"), ""],
        [cell("Ortho Deductible"), value_cell("ortho_deductible"), ""],
        # Common History header directly below Ortho Deductible
        [Paragraph("History", header_style), "", ""],
        [cell("Exam"), value_cell("exam"), ""],
        [cell("Prophy"), value_cell("prophy"), ""],
        [cell("Bitewings"), value_cell("bitewings"), ""],
        [cell("Fluoride"), value_cell("fluoride"), ""],
        [cell("Pano/ FMX"), value_cell("pano_fmx"), ""],
        # Empty bar: club columns with header background
        ["", "", ""],
        [cell("Verified By"), value_cell("verified_by"), ""],
        [cell("Date Verified"), value_cell("date_verified"), ""],
    ]
    for note in values.get("_extra_plan_notes") or []:
        category = str(note.get("category") or "").strip()
        note_text = str(note.get("value") or "").strip()
        if category and note_text:
            frequencies_rows.append([cell(category), cell(""), cell(note_text, bold=True)])
    if ev:
        # Header, subheader, and procedure rows through Age Limit on Sealants.
        # FMX/Pano Shared freq is omitted from the EV file.
        frequencies_rows = frequencies_rows[:5] + frequencies_rows[6:13]
        # Section header, Orthodontics coverage, Age Limits, Lifetime Max, LTM Remaining.
        orthodontics_rows = orthodontics_rows[:5]
        orthodontics_rows.append([cell("Verified By"), value_cell("verified_by"), ""])
        orthodontics_rows.append([cell("Date Verified"), value_cell("date_verified"), ""])
    table_data = (
        personal_rows
        + benefit_rows
        + coverage_rows
        + frequencies_rows
        + orthodontics_rows
    )

    frequencies_start = len(personal_rows) + len(benefit_rows) + len(coverage_rows)
    orthodontics_start = frequencies_start + len(frequencies_rows)
    section_header_rows = [
        0,
        len(personal_rows),
        len(personal_rows) + len(benefit_rows),
        frequencies_start,
    ]
    if orthodontics_rows:
        section_header_rows.append(orthodontics_start)
    frequencies_subheader_row = frequencies_start + 1
    if ev:
        frequencies_merged_value_rows = [
            frequencies_start + 9,  # Age Limit on Fluoride?
            frequencies_start + 11,  # Age Limit on Sealants
        ]
        frequencies_full_span_rows = []
        history_value_span_rows = [
            orthodontics_start + 2,  # Age Limits
            orthodontics_start + 3,  # Ortho Lifetime Max
            orthodontics_start + 4,  # Ortho LTM Remaining
            orthodontics_start + 5,  # Verified By
            orthodontics_start + 6,  # Date Verified
        ]
    else:
        # Ortho Deductible is offset 5; History header is the next row.
        orthodontics_history_header_row = orthodontics_start + 6
        # Within frequencies_rows: merged value cells (Percentage + Limitations)
        frequencies_merged_value_rows = [
            frequencies_start + 5,  # FMX/Pano Shared freq? Yes/No
            frequencies_start + 10,  # Age Limit on Fluoride?
            frequencies_start + 12,  # Age Limit on Sealants
            frequencies_start + 13,  # Perm Molars only?
            frequencies_start + 16,  # Fillings Downgrade(D2391)
            frequencies_start + 19,  # Crowns Downgrade:
            frequencies_start + 21,  # Paid at Prep or Seat Date?
            frequencies_start + 25,  # Frequency of D4910 combined with D1110?
            frequencies_start + 27,  # How many quads allowed in one day?
        ]
        if bone_graft_from_note:
            frequencies_merged_value_rows.append(
                frequencies_start + frequencies_rows.index(bone_graft_row)
            )
        frequencies_full_span_rows = [
            frequencies_start + 14,  # empty spacer after Perm Molars
            frequencies_start + 17,  # empty spacer after Downgrades
            frequencies_start + 23,  # empty spacer after Endo D3310
            frequencies_start + 30,  # empty spacer after D4355 FMD
            frequencies_start + 32,  # empty spacer after D5110 Denture
        ]
        # Ortho / History detail rows: value spans Percentage + Limitations.
        history_value_span_rows = [
            orthodontics_start + 2,  # Age Limits
            orthodontics_start + 3,  # Ortho Lifetime Max
            orthodontics_start + 4,  # Ortho LTM Remaining
            orthodontics_start + 5,  # Ortho Deductible
            orthodontics_start + 7,  # Exam
            orthodontics_start + 8,  # Prophy
            orthodontics_start + 9,  # Bitewings
            orthodontics_start + 10,  # Fluoride
            orthodontics_start + 11,  # Pano/ FMX
            orthodontics_start + 13,  # Verified By
            orthodontics_start + 14,  # Date Verified
        ]
        # Empty colored bar after Pano/FMX (club all columns, header background).
        orthodontics_empty_bar_row = orthodontics_start + len(orthodontics_rows) - 3
    # Earlier sections + selected Frequencies rows: value spans Percentage + Limitations.
    value_span_rows = [
        idx
        for idx in range(frequencies_start)
        if idx not in section_header_rows
    ] + frequencies_merged_value_rows + history_value_span_rows

    col_widths = [3.35 * inch, 1.05 * inch, 3.2 * inch]
    table = Table(table_data, colWidths=col_widths, hAlign="LEFT")
    style_commands = [
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (1, 0), (1, -1), 2),
        ("RIGHTPADDING", (1, 0), (1, -1), 2),
        # EV adds the Orthodontics rows and still has to fit on one page.
        ("TOPPADDING", (0, 0), (-1, -1), 1 if ev else 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1 if ev else 2),
        ("BOX", (0, 0), (-1, -1), 1, border),
        ("INNERGRID", (0, 0), (-1, -1), 1, border),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
    ]
    for row_idx in section_header_rows:
        style_commands.extend(
            [
                ("SPAN", (0, row_idx), (last_col, row_idx)),
                ("BACKGROUND", (0, row_idx), (last_col, row_idx), header_bg),
                ("TEXTCOLOR", (0, row_idx), (last_col, row_idx), colors.white),
                ("ALIGN", (0, row_idx), (last_col, row_idx), "CENTER"),
            ]
        )
    for row_idx in value_span_rows:
        style_commands.append(("SPAN", (1, row_idx), (last_col, row_idx)))
    for row_idx in frequencies_full_span_rows:
        style_commands.append(("SPAN", (0, row_idx), (last_col, row_idx)))
        style_commands.append(("TOPPADDING", (0, row_idx), (last_col, row_idx), 1))
        style_commands.append(("BOTTOMPADDING", (0, row_idx), (last_col, row_idx), 1))
    if not ev:
        style_commands.extend(
            [
                (
                    "SPAN",
                    (0, orthodontics_history_header_row),
                    (last_col, orthodontics_history_header_row),
                ),
                (
                    "BACKGROUND",
                    (0, orthodontics_history_header_row),
                    (last_col, orthodontics_history_header_row),
                    header_bg,
                ),
                (
                    "TEXTCOLOR",
                    (0, orthodontics_history_header_row),
                    (last_col, orthodontics_history_header_row),
                    colors.white,
                ),
                (
                    "ALIGN",
                    (0, orthodontics_history_header_row),
                    (last_col, orthodontics_history_header_row),
                    "CENTER",
                ),
                ("SPAN", (0, orthodontics_empty_bar_row), (last_col, orthodontics_empty_bar_row)),
                (
                    "BACKGROUND",
                    (0, orthodontics_empty_bar_row),
                    (last_col, orthodontics_empty_bar_row),
                    header_bg,
                ),
            ]
        )
    style_commands.extend(
        [
            (
                "BACKGROUND",
                (0, frequencies_subheader_row),
                (last_col, frequencies_subheader_row),
                header_bg,
            ),
            (
                "TEXTCOLOR",
                (0, frequencies_subheader_row),
                (last_col, frequencies_subheader_row),
                colors.white,
            ),
            (
                "ALIGN",
                (0, frequencies_subheader_row),
                (last_col, frequencies_subheader_row),
                "CENTER",
            ),
        ]
    )
    table.setStyle(TableStyle(style_commands))

    story = [table]
    note = OUTPUT_PDF_SOURCE_NOTES.get(str(source or "").strip().lower())
    if not note:
        note = (mapped_pdf_source(source) or {}).get("output_note")
    if note:
        from reportlab.platypus import Spacer

        story.append(Spacer(1, 4))
        story.append(Paragraph(note, bold_style))
    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()


PAGE_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ page.title }}</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; }
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            background: #f5f7fb;
            color: #333;
        }
        .sidebar {
            position: fixed;
            left: 0;
            top: 0;
            bottom: 0;
            width: 280px;
            background: linear-gradient(180deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 24px 0;
            overflow-y: auto;
        }
        .sidebar-header { padding: 0 24px 24px; }
        .sidebar-header h1 { font-size: 1.4em; }
        .sidebar-header p { opacity: 0.85; font-size: 0.9em; margin-top: 4px; }
        .menu-group-header {
            padding: 18px 24px 8px;
            font-size: 0.75em;
            letter-spacing: 0.08em;
            text-transform: uppercase;
            opacity: 0.8;
        }
        .menu-item {
            padding: 12px 24px;
            cursor: pointer;
            opacity: 0.9;
        }
        .menu-item:hover, .menu-item.active { background: rgba(255,255,255,0.15); opacity: 1; }
        .main-content { margin-left: 280px; padding: 32px 40px; }
        .section {
            background: white;
            border-radius: 12px;
            padding: 32px;
            box-shadow: 0 8px 24px rgba(102, 126, 234, 0.12);
            width: 100%;
            max-width: none;
        }
        h2 { margin-bottom: 8px; }
        .hint { color: #666; margin-bottom: 24px; }
        /* The form is laid out like the output PDF (FORM_LAYOUT). */
        .pdf-form {
            width: 100%;
            max-width: 980px;
            margin: 0 auto;
            border-collapse: collapse;
            table-layout: fixed;
            font-family: Helvetica, Arial, sans-serif;
            background: white;
        }
        .pdf-form col.label-col { width: 36%; }
        .pdf-form col.percent-col { width: 20%; }
        .pdf-form th, .pdf-form td {
            border: 1px solid #333;
            padding: 5px 8px;
            vertical-align: middle;
        }
        .pdf-form th.section-bar, .pdf-form th.column-head {
            background: #60caf3;
            color: #fff;
            text-align: center;
            font-size: 15px;
            text-shadow: 0 1px 1px rgba(0, 0, 0, 0.35);
        }
        .pdf-form th.column-head { font-size: 13px; }
        .pdf-form td.gap-row { padding: 0; height: 12px; }
        .pdf-form label { margin: 0; font-size: 14px; font-weight: 400; color: #222; }
        .pdf-form input[type="text"] {
            padding: 6px 8px;
            font-size: 14px;
            font-family: inherit;
            border: 1px solid #c4c9d4;
            border-radius: 4px;
        }
        .field-pair { display: flex; gap: 10px; }
        .field-pair .field { flex: 1 1 0; min-width: 0; }
        .pdf-form .field label.sub-label { font-size: 11px; color: #555; margin-bottom: 2px; }
        .req-tag {
            display: inline-block;
            margin-top: 3px;
            padding: 0 6px;
            border-radius: 3px;
            font-size: 11px;
            line-height: 16px;
            font-weight: 600;
        }
        .req-tag.ev { color: #7a5c00; background: #fdf3d3; }
        .req-tag.bv { display: none; }
        .req-tag.none { color: #5f6673; background: none; padding: 0; font-weight: 400; }
        .req-tag.ev.missing { color: #fff; background: #8a6a00; }
        .req-legend { max-width: 980px; margin: 0 auto 10px; font-size: 13px; color: #444; }
        .req-legend .req-tag { margin: 0 4px 0 0; }
        .req-legend > span { margin-right: 18px; white-space: nowrap; }
        .form-group { margin-bottom: 0; }
        label { display: block; font-weight: 600; margin-bottom: 6px; font-size: 0.92em; }
        input[type="text"], input[type="date"], input[type="file"], select {
            width: 100%;
            padding: 10px 12px;
            border: 2px solid #ddd;
            border-radius: 8px;
            font-size: 15px;
            background: white;
        }
        input[type="text"]:focus, input[type="date"]:focus { outline: none; border-color: #667eea; }
        input.field-invalid,
        .date-field.field-invalid {
            border: 2px solid #d32f2f;
            box-shadow: 0 0 0 1px #d32f2f;
        }
        input.field-invalid-ev,
        .date-field.field-invalid-ev {
            border: 2px solid #b8860b;
            box-shadow: 0 0 0 1px #b8860b;
        }
        .payer-mismatch {
            margin: 6px 0 0;
            color: #b71c1c;
            font-size: 0.85em;
        }
        .date-field {
            position: relative;
            display: flex;
            align-items: center;
            border: 1px solid #c4c9d4;
            border-radius: 4px;
            background: white;
        }
        .date-field:focus-within { border-color: #667eea; }
        .date-field:has(input[readonly]) { background: #f4f5f9; }
        .upload-box .form-group + .form-group { margin-top: 12px; }
        .pdf-form .date-field input[type="text"] {
            flex: 1;
            min-width: 0;
            width: auto;
            border: none;
            background: transparent;
            padding-right: 4px;
        }
        .date-field input[type="text"]:focus { border-color: transparent; }
        .date-field input[type="date"] {
            width: 36px;
            border: none;
            background: transparent;
            padding: 8px 8px 8px 0;
        }
        .date-field input[type="date"]::-webkit-datetime-edit,
        .date-field input[type="date"]::-webkit-inner-spin-button {
            display: none;
        }
        /* Keeps a field reached with Tab clear of the sticky action bar. */
        .pdf-form input { scroll-margin: 40px 0 180px; }
        .action-bar {
            position: sticky;
            bottom: 0;
            z-index: 10;
            max-width: 980px;
            margin: 16px auto 0;
            padding: 12px 0;
            background: white;
            border-top: 1px solid #d5d9e2;
        }
        .action-bar .status { max-height: 84px; overflow-y: auto; }
        .actions { display: flex; gap: 10px; flex-wrap: wrap; }
        button {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 12px 25px;
            border: none;
            border-radius: 8px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 600;
        }
        button.secondary { background: #5c6bc0; }
        button:disabled {
            background: #c5c9d6;
            color: #fff;
            cursor: not-allowed;
        }
        input[readonly] {
            background: #f4f5f9;
            color: #333;
        }
        .form-toolbar {
            display: flex;
            justify-content: flex-end;
            max-width: 980px;
            margin: 0 auto 10px;
        }
        #edit-filled-btn { padding: 10px 18px; font-size: 14px; }
        .status {
            margin: 0 0 12px;
            padding: 12px 16px;
            border-radius: 8px;
            display: none;
        }
        .status.info { display: block; background: #eef2ff; color: #3730a3; }
        .status.error { display: block; background: #fdecea; color: #b71c1c; }
        .status.success { display: block; background: #e8f5e9; color: #1b5e20; }
        .pdf-network-warning {
            color: #c62828;
            font-size: 13px;
            font-weight: 600;
            margin: 6px 0 0;
        }
        input.needs-network {
            border-color: #c62828 !important;
            box-shadow: 0 0 0 2px rgba(198, 40, 40, 0.15);
        }
        .upload-box {
            border: 2px dashed #c5cae9;
            border-radius: 10px;
            padding: 16px;
            max-width: 980px;
            margin: 0 auto 16px;
            background: #f8f9ff;
        }
        .modal-overlay {
            display: none;
            position: fixed;
            inset: 0;
            background: rgba(15, 23, 42, 0.55);
            z-index: 1000;
            align-items: center;
            justify-content: center;
            padding: 24px;
        }
        .modal-overlay.open { display: flex; }
        .modal {
            background: #fff;
            border-radius: 12px;
            width: min(920px, 100%);
            height: min(90vh, 860px);
            display: flex;
            flex-direction: column;
            box-shadow: 0 20px 50px rgba(0,0,0,0.25);
            overflow: hidden;
        }
        .modal-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            padding: 14px 18px;
            border-bottom: 1px solid #e5e7eb;
            background: #f8fafc;
        }
        .modal-header h3 { font-size: 1.05em; }
        .modal-close {
            background: #64748b;
            padding: 8px 14px;
            font-size: 14px;
        }
        .modal-body { flex: 1; min-height: 0; background: #e2e8f0; }
        .modal-body iframe {
            width: 100%;
            height: 100%;
            border: 0;
            background: #fff;
        }
        .loader-overlay {
            display: none;
            position: fixed;
            inset: 0;
            z-index: 1100;
            background: rgba(15, 23, 42, 0.45);
            align-items: center;
            justify-content: center;
            padding: 24px;
        }
        .loader-overlay.open { display: flex; }
        .loader-card {
            background: #fff;
            border-radius: 12px;
            padding: 28px 32px;
            min-width: 240px;
            display: flex;
            flex-direction: column;
            align-items: center;
            gap: 14px;
            box-shadow: 0 16px 40px rgba(0, 0, 0, 0.2);
        }
        .loader-spinner {
            width: 42px;
            height: 42px;
            border: 4px solid #e0e7ff;
            border-top-color: #667eea;
            border-radius: 50%;
            animation: imagen-spin 0.8s linear infinite;
        }
        .loader-card p {
            margin: 0;
            color: #1e293b;
            font-weight: 600;
            text-align: center;
        }
        @keyframes imagen-spin {
            to { transform: rotate(360deg); }
        }
    </style>
</head>
<body>
    {% macro field_input(key) %}
    {% set current = values.get(key, '') %}
    {% if key in date_fields %}
    <div class="date-field">
        <input type="text" id="{{ key }}" name="{{ key }}" placeholder="MM/DD/YYYY" maxlength="10" inputmode="numeric" value="{{ current }}" autocomplete="off"{% if current %} readonly{% endif %}{% if key in ev_field_keys %} data-ev-field="1"{% elif key in optional_field_keys %} data-optional="1"{% endif %} title="{{ field_labels.get(key, key) }}">
        <input type="date" id="{{ key }}_picker" aria-label="Choose date" value="{{ date_input_value(current) }}"{% if current %} disabled{% endif %}>
    </div>
    {% else %}
    <input type="text" id="{{ key }}" name="{{ key }}" placeholder="{{ placeholders.get(key, '') }}" value="{{ current }}"{% if current %} readonly{% endif %}{% if key in ev_field_keys %} data-ev-field="1"{% elif key in optional_field_keys %} data-optional="1"{% endif %} title="{{ field_labels.get(key, key) }}">
    {% endif %}
    {% endmacro %}
    {% macro field_cell(key, sub_label='') %}
    <div class="field">
        {% if sub_label %}<label class="sub-label" for="{{ key }}">{{ sub_label }}</label>{% endif %}
        {{ field_input(key) }}
        {% if key in ev_field_keys %}<span class="req-tag ev" data-for="{{ key }}">EV required</span>
        {% elif key in optional_field_keys %}<span class="req-tag none" data-for="{{ key }}">Not required</span>
        {% else %}<span class="req-tag bv" data-for="{{ key }}"></span>{% endif %}
        {% if key == 'pms_payer' %}
        <p id="pms-payer-pdf-note" class="payer-mismatch" hidden></p>
        {% endif %}
    </div>
    {% endmacro %}
    <div class="sidebar">
        <div class="sidebar-header">
            <h1>Excel Tools</h1>
            <p>Automation Suite</p>
        </div>
        <div class="menu-group-header">{{ page.menu_group }}</div>
        <div class="menu-item" onclick="window.location.href='/comparison'">Comparison Tool</div>
        <div class="menu-item active">{{ page.title }}</div>
    </div>
    <div class="main-content">
        <div class="section">
            <h2>{{ page.title }}</h2>
            <p class="hint">This form follows the output PDF row by row. Values from the allocation Link fill in automatically. Select the PDF source, upload the PDF, then complete the fields that are still empty.</p>
            <form id="imagen-row-form">
                <div class="upload-box">
                    <div class="form-group">
                        <label for="pdf_source">PDF source</label>
                        <select id="pdf_source" name="pdf_source">
                            <option value="">Select PDF source</option>
                            {% for value, label in pdf_sources %}
                            <option value="{{ value }}">{{ label }}</option>
                            {% endfor %}
                        </select>
                    </div>
                    <div class="form-group" style="margin-bottom: 0;">
                        <label for="pdf">Upload PDF</label>
                        <input type="file" id="pdf" name="pdf" accept="application/pdf,.pdf" disabled>
                        <p id="pdf-network-warning" class="pdf-network-warning" role="alert" hidden>
                            Fill Provider Network Status with In or Out to upload the PDF.
                        </p>
                        <p id="pdf-patient-note" class="pdf-network-warning" role="alert" hidden></p>
                    </div>
                </div>
                <div class="form-toolbar">
                    <button type="button" class="secondary" id="edit-filled-btn">Edit filled fields</button>
                </div>
                <div class="req-legend">
                    <span><span class="req-tag ev">EV required</span>needed for both forms</span>
                    <span>No label: needed for the BV form only</span>
                    <span><span class="req-tag none">Not required</span>can stay empty</span>
                </div>
                <input type="hidden" id="bone_graft_d7953_source" name="bone_graft_d7953_source" value="{{ values.get('bone_graft_d7953_source', '') }}">
                <input type="hidden" id="plan_note_manifest" name="plan_note_manifest" value="[]">
                <input type="hidden" id="manual_fields" name="manual_fields" value="[]">
                <input type="hidden" id="pms_payer_link" name="pms_payer_link" value="{{ values.get('pms_payer', '') }}">
                <table class="pdf-form">
                    <colgroup><col class="label-col"><col class="percent-col"><col></colgroup>
                    {% for section_title, rows in form_layout %}
                    <tbody>
                        <tr><th class="section-bar" colspan="3">{{ section_title or '\u00a0' }}</th></tr>
                        {% for row in rows %}
                        {% if row.gap %}
                        <tr><td class="gap-row" colspan="3"></td></tr>
                        {% elif row.columns %}
                        <tr>
                            <th class="column-head"></th>
                            {% for name in row.columns %}<th class="column-head">{{ name }}</th>{% endfor %}
                        </tr>
                        {% elif row.fields %}
                        <tr>
                            <td><label class="row-label" for="{{ row.fields[0][0] }}">{{ row.label }}</label></td>
                            <td colspan="2"><div class="field-pair">
                                {% for key, sub_label in row.fields %}{{ field_cell(key, sub_label) }}{% endfor %}
                            </div></td>
                        </tr>
                        {% else %}
                        <tr>
                            <td><label class="row-label" for="{{ row.percentage }}">{{ row.label }}</label></td>
                            <td>{{ field_cell(row.percentage) }}</td>
                            <td>{% if row.limitations %}{{ field_cell(row.limitations) }}{% endif %}</td>
                        </tr>
                        {% endif %}
                        {% endfor %}
                    </tbody>
                    {% endfor %}
                </table>
                <div class="action-bar">
                    <div id="status" class="status" role="status"></div>
                    <div class="actions">
                        <button type="button" class="secondary" id="preview-btn">Preview</button>
                        <button type="submit" id="process-btn" disabled>Process BV form</button>
                        <button type="button" id="process-ev-btn" disabled>Process EV Form</button>
                        <button type="button" id="plan-build-btn" disabled>Download Plan Build</button>
                    </div>
                </div>
            </form>
        </div>
    </div>
    <div id="preview-loader" class="loader-overlay" aria-live="polite" aria-hidden="true">
        <div class="loader-card">
            <div class="loader-spinner" aria-hidden="true"></div>
            <p id="preview-loader-text">Filling details…</p>
        </div>
    </div>
    <div class="modal-overlay" id="preview-modal" aria-hidden="true">
        <div class="modal" role="dialog" aria-modal="true" aria-labelledby="preview-title">
            <div class="modal-header">
                <h3 id="preview-title">PDF Preview</h3>
                <button type="button" class="modal-close" id="preview-close">Close</button>
            </div>
            <div class="modal-body">
                <iframe id="preview-frame" title="Imagen row PDF preview"></iframe>
            </div>
        </div>
    </div>
    <script>
        const form = document.getElementById('imagen-row-form');
        const statusEl = document.getElementById('status');
        const previewModal = document.getElementById('preview-modal');
        const previewFrame = document.getElementById('preview-frame');
        const previewLoader = document.getElementById('preview-loader');
        const previewLoaderText = document.getElementById('preview-loader-text');
        let previewObjectUrl = null;
        let filledFieldsEditable = false;
        const pdfFilledKeys = new Set();
        // Link values a PDF replaced, restored when the PDF source changes.
        const pdfReplacedValues = {};
        // The file (and PDF source) whose values are already in the form.
        // Preview / Process reuse them instead of reading the PDF again
        // (OCR of a scanned PDF takes tens of seconds).
        let lastReadPdfKey = null;
        let lastReadPlanNotes = [];
        // Sources that read In- or Out-of-network values (Guardian, Principal): the
        // upload waits for In / Out in Provider Network Status.
        const networkPdfSources = new Set({{ network_pdf_sources | tojson }});
        let lastReadNetwork = '';
        function networkChoice(text) {
            const value = String(text || '').trim().toLowerCase();
            // PAGE_TEMPLATE is not a raw string: write regex escapes doubled.
            if (/\\bout(?![a-z])|\\boon\\b/.test(value)) return 'out';
            if (/\\bin(?![a-z])|\\binn\\b/.test(value)) return 'in';
            return '';
        }
        function currentNetwork() {
            const status = document.getElementById('provider_network_status');
            return networkChoice(status ? status.value : '');
        }
        function sourceNeedsNetwork() {
            return networkPdfSources.has(document.getElementById('pdf_source').value);
        }
        function updatePdfUploadAllowed() {
            const source = document.getElementById('pdf_source').value;
            const pdfInput = document.getElementById('pdf');
            const warning = document.getElementById('pdf-network-warning');
            const waiting = Boolean(source) && sourceNeedsNetwork() && !currentNetwork();
            pdfInput.disabled = !source || waiting;
            if (warning) warning.hidden = !waiting;
            const status = document.getElementById('provider_network_status');
            if (status) status.classList.toggle('needs-network', waiting);
        }
        function uploadedPdfKey(file) {
            const source = document.getElementById('pdf_source').value;
            return [source, currentNetwork(), file.name, file.size, file.lastModified].join('|');
        }

        function lockFilledInput(input) {
            if (!input || input.type !== 'text') return;
            if (!String(input.value || '').trim()) return;
            input.readOnly = true;
            input.dataset.filledLock = '1';
            const picker = document.getElementById(input.id + '_picker');
            if (picker) picker.disabled = true;
        }

        function unlockFilledFields() {
            filledFieldsEditable = true;
            form.querySelectorAll('input[data-filled-lock]').forEach(function (input) {
                input.readOnly = false;
                delete input.dataset.filledLock;
                const picker = document.getElementById(input.id + '_picker');
                if (picker) picker.disabled = false;
            });
            const button = document.getElementById('edit-filled-btn');
            if (button) {
                button.disabled = true;
                button.textContent = 'Filled fields are editable';
            }
        }

        function setPreviewLoading(active, message) {
            if (message && previewLoaderText) previewLoaderText.textContent = message;
            if (!previewLoader) return;
            previewLoader.classList.toggle('open', active);
            previewLoader.setAttribute('aria-hidden', active ? 'false' : 'true');
            const button = document.getElementById('preview-btn');
            if (button) button.disabled = active;
            updateProcessButton();
        }

        const EV_PLAN_NOTE_FIELDS = {{ ev_plan_note_fields|tojson }};
        let validationScope = 'bv';

        function fieldsForScope(scope) {
            if (scope === 'ev') return form.querySelectorAll('input[type="text"][data-ev-field]');
            return form.querySelectorAll('input[type="text"]');
        }

        const ddInsEvKeys = new Set({{ dd_ins_ev_field_keys | tojson }});
        const ddToolkitEvKeys = new Set({{ dd_toolkit_ev_field_keys | tojson }});
        // Sources read from imagen_mappings/*.json: {source: EV required keys}.
        const mappedSourceEvKeys = {{ mapped_source_ev_field_keys | tojson }};

        function fieldIsRequired(input, scope) {
            // Percentage / Limitations: only needed when the PDF says
            // "Other - See plan notes" for that row.
            if (input && input.dataset.optional && !input.dataset.planNote) return false;
            const source = document.getElementById('pdf_source');
            const sourceValue = source ? source.value : '';
            if (
                input && input.id === 'plan_id' &&
                (
                    sourceValue === 'metlife' ||
                    sourceValue === 'dd_ins' ||
                    sourceValue === 'dd_toolkit'
                )
            ) {
                return false;
            }
            if (input && scope === 'ev' && sourceValue === 'dd_ins') {
                return ddInsEvKeys.has(input.id);
            }
            if (input && scope === 'ev' && sourceValue === 'dd_toolkit') {
                return ddToolkitEvKeys.has(input.id);
            }
            if (input && Object.prototype.hasOwnProperty.call(mappedSourceEvKeys, sourceValue)) {
                const mappedKeys = mappedSourceEvKeys[sourceValue];
                if (input.id === 'plan_id' && mappedKeys.indexOf('plan_id') === -1) return false;
                if (scope === 'ev') return mappedKeys.indexOf(input.id) !== -1;
            }
            return true;
        }

        function textFieldsAreFilled(scope) {
            const fields = fieldsForScope(scope || 'bv');
            if (!fields.length) return false;
            return Array.prototype.every.call(fields, function (input) {
                if (!fieldIsRequired(input, scope || 'bv')) return true;
                return String(input.value || '').trim() !== '';
            });
        }

        function updateProcessButton() {
            const loading = previewLoader && previewLoader.classList.contains('open');
            const bvButton = document.getElementById('process-btn');
            const evButton = document.getElementById('process-ev-btn');
            if (bvButton) bvButton.disabled = loading || !textFieldsAreFilled('bv');
            if (evButton) evButton.disabled = loading || !textFieldsAreFilled('ev');
            // Missing details stay blank in the text file; only the patient is needed.
            const planButton = document.getElementById('plan-build-btn');
            const patient = document.getElementById('patient_name');
            if (planButton) planButton.disabled = loading || !patient || !patient.value.trim();
            if (fieldValidationOn) showFieldValidation(validationScope);
        }

        let fieldValidationOn = false;

        // 'ev' (needed for the EV and BV forms), 'bv' (BV only) or 'none'.
        function requirementOf(input) {
            if (input.hasAttribute('data-ev-field') && fieldIsRequired(input, 'ev')) return 'ev';
            return fieldIsRequired(input, 'bv') ? 'bv' : 'none';
        }

        const REQUIREMENT_TEXT = {
            ev: 'EV required', bv: '', none: 'Not required'
        };

        // Which fields are required depends on the PDF source and plan notes.
        function updateRequirementTags() {
            form.querySelectorAll('.req-tag[data-for]').forEach(function (tag) {
                const input = document.getElementById(tag.dataset.for);
                const need = requirementOf(input);
                tag.textContent = REQUIREMENT_TEXT[need];
                ['ev', 'bv', 'none'].forEach(function (name) {
                    tag.classList.toggle(name, name === need);
                });
            });
        }

        function showFieldValidation(scope) {
            const active = scope || validationScope || 'bv';
            let firstInvalid = null;
            form.querySelectorAll('.req-tag[data-for]').forEach(function (tag) {
                const input = document.getElementById(tag.dataset.for);
                const need = requirementOf(input);
                const empty = (need === 'ev' || (need === 'bv' && active !== 'ev')) &&
                    String(input.value || '').trim() === '';
                const box = input.closest('.date-field') || input;
                box.classList.toggle('field-invalid', empty && need === 'bv');
                box.classList.toggle('field-invalid-ev', empty && need === 'ev');
                tag.classList.toggle('missing', empty);
                if (empty && !firstInvalid) firstInvalid = input.closest('tr');
            });
            return firstInvalid;
        }

        function clearFieldValidation() {
            fieldValidationOn = false;
            form.querySelectorAll('.field-invalid, .field-invalid-ev, .missing').forEach(function (item) {
                item.classList.remove('field-invalid', 'field-invalid-ev', 'missing');
            });
        }

        function toIsoDate(text) {
            const match = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(String(text || '').trim());
            if (!match) return '';
            const month = match[1].padStart(2, '0');
            const day = match[2].padStart(2, '0');
            return match[3] + '-' + month + '-' + day;
        }

        function toUsDate(iso) {
            const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || '').trim());
            if (!match) return '';
            return match[2] + '/' + match[3] + '/' + match[1];
        }

        function isRealIsoDate(iso) {
            const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
            if (!match) return false;
            const year = Number(match[1]);
            const month = Number(match[2]);
            const day = Number(match[3]);
            const parsed = new Date(year, month - 1, day);
            return parsed.getFullYear() === year && parsed.getMonth() === month - 1 && parsed.getDate() === day;
        }

        document.querySelectorAll('.date-field').forEach(function (wrap) {
            const textInput = wrap.querySelector('input[type="text"]');
            const picker = wrap.querySelector('input[type="date"]');
            if (!textInput || !picker) return;
            textInput.addEventListener('input', function () {
                const digits = textInput.value.replace(/\D/g, '').slice(0, 8);
                if (digits.length > 4) {
                    textInput.value = digits.slice(0, 2) + '/' + digits.slice(2, 4) + '/' + digits.slice(4);
                } else if (digits.length > 2) {
                    textInput.value = digits.slice(0, 2) + '/' + digits.slice(2);
                } else {
                    textInput.value = digits;
                }
            });
            function commitTextDate() {
                const iso = toIsoDate(textInput.value);
                if (!iso || !isRealIsoDate(iso)) {
                    textInput.value = '';
                    picker.value = '';
                    markManual(textInput);
                    updateProcessButton();
                    return;
                }
                textInput.value = toUsDate(iso);
                picker.value = iso;
                markManual(textInput);
                updateProcessButton();
            }
            textInput.addEventListener('change', commitTextDate);
            textInput.addEventListener('blur', commitTextDate);
            picker.addEventListener('change', function () {
                if (!picker.value || !isRealIsoDate(picker.value)) {
                    textInput.value = '';
                    picker.value = '';
                    markManual(textInput);
                    updateProcessButton();
                    return;
                }
                textInput.value = toUsDate(picker.value);
                markManual(textInput);
                updateProcessButton();
            });
        });

        function showStatus(message, kind) {
            statusEl.className = 'status ' + kind;
            statusEl.textContent = message;
        }

        function formDataWithoutPdf() {
            const data = new FormData(form);
            data.delete('pdf');
            return data;
        }

        function closePreview() {
            previewModal.classList.remove('open');
            previewModal.setAttribute('aria-hidden', 'true');
            previewFrame.removeAttribute('src');
            if (previewObjectUrl) {
                URL.revokeObjectURL(previewObjectUrl);
                previewObjectUrl = null;
            }
        }

        async function requestPdf(url) {
            const res = await fetch(url, { method: 'POST', body: formDataWithoutPdf() });
            if (!res.ok) {
                let message = 'Request failed.';
                try {
                    const payload = await res.json();
                    message = payload.error || message;
                } catch (err) {}
                throw new Error(message);
            }
            const blob = await res.blob();
            blob.fileName = responseFileName(res);
            return blob;
        }

        // The server names the file (output_pdf_download_name).
        function responseFileName(res) {
            const header = res.headers.get('Content-Disposition') || '';
            const encoded = /filename\\*=UTF-8''([^;]+)/i.exec(header);
            if (encoded) return decodeURIComponent(encoded[1]);
            const plain = /filename="?([^";]+)"?/i.exec(header);
            return plain ? plain[1] : 'imagen-row.pdf';
        }

        function uploadPdfNameError(filename, patientName, payer) {
            const part = function (value) {
                return String(value || '').replace(/[\\\\/:*?"<>|]/g, '').trim().replace(/\s+/g, ' ').toLowerCase();
            };
            const patient = part(patientName);
            const payerPart = part(payer);
            const expected = String(patientName || '').trim() + ' - ' + String(payer || '').trim() + '.pdf';
            if (!patient && !payerPart) return '';
            if (!patient || !payerPart) {
                return 'Open the patient link before uploading a PDF. Patient Name and (PMS) Payer are required to check the file.';
            }
            let base = String(filename || '').trim();
            if (base.toLowerCase().endsWith('.pdf')) base = base.slice(0, -4);
            const stem = part(base);
            const mismatch = 'This PDF does not match the patient on this link. Upload ' + expected + '.';
            if (stem.slice(0, patient.length) !== patient) return mismatch;
            let rest = stem.slice(patient.length);
            const boundary = rest.charAt(0);
            if (boundary && boundary !== ' ' && boundary !== '-') return mismatch;
            while (rest.charAt(0) === ' ' || rest.charAt(0) === '-') rest = rest.slice(1);
            if (rest === payerPart || rest.slice(-(payerPart.length + 1)) === ' ' + payerPart) return '';
            return mismatch;
        }

        const payerLinkInput = document.getElementById('pms_payer_link');
        let payerLinkFrozen = false;
        // MetLife and DD INS write a fixed (PMS) Payer; the link payer is kept for the file name check.
        const sourcePayers = {{ pdf_source_payers | tojson }};
        let payerBeforeSource = null;
        function rememberLinkPayer() {
            if (payerLinkFrozen || !payerLinkInput) return;
            const source = document.getElementById('pdf_source');
            if (
                source && sourcePayers[source.value] &&
                payerBeforeSource !== null &&
                String(payerBeforeSource).trim()
            ) {
                return;
            }
            const payer = document.getElementById('pms_payer');
            if (payer) payerLinkInput.value = payer.value;
        }
        const payerField = document.getElementById('pms_payer');
        if (payerField) payerField.addEventListener('input', rememberLinkPayer);

        function applySourcePayer(sourceValue) {
            const payer = document.getElementById('pms_payer');
            if (!payer) return;
            const fixedPayer = sourcePayers[sourceValue];
            if (fixedPayer) {
                if (payerBeforeSource === null) payerBeforeSource = payer.value;
                if (payerLinkInput && !String(payerLinkInput.value || '').trim()) {
                    payerLinkInput.value = fixedPayer;
                }
                payer.value = fixedPayer;
                updateProcessButton();
                return;
            }
            if (payerBeforeSource !== null) {
                payer.value = payerBeforeSource;
                payerBeforeSource = null;
                updateProcessButton();
            }
        }

        function setPayerPdfNote(message) {
            const note = document.getElementById('pms-payer-pdf-note');
            if (!note) return;
            const text = String(message || '').trim();
            note.textContent = text;
            note.hidden = !text;
        }

        // Family PDFs (DD WI): the file name's patient is not in the PDF.
        function setPatientNote(message) {
            const note = document.getElementById('pdf-patient-note');
            if (!note) return;
            note.textContent = message || '';
            note.hidden = !message;
        }

        async function fillFromUploadedPdf(force) {
            const pdfInput = document.getElementById('pdf');
            if (!pdfInput.files.length) {
                lastReadPdfKey = null;
                lastReadPlanNotes = [];
                renderPlanNoteFields([]);
                setPayerPdfNote('');
                return { ok: true, updated: [], planNotes: [] };
            }
            const pdfKey = uploadedPdfKey(pdfInput.files[0]);
            if (!force && pdfKey === lastReadPdfKey) {
                // Already filled from this file; keep the form as it is
                // (including any edits made since).
                return { ok: true, updated: [], planNotes: lastReadPlanNotes, cached: true };
            }
            const data = new FormData(form);
            rememberLinkPayer();
            data.set('pdf', pdfInput.files[0]);
            showStatus('Reading PDF…', 'info');
            try {
                const res = await fetch('{{ page.path }}/extract-pdf', { method: 'POST', body: data });
                const payload = await res.json();
                if (!res.ok) {
                    showStatus(payload.error || 'Could not read PDF.', 'error');
                    setPayerPdfNote('');
                    return { ok: false, updated: [], planNotes: [] };
                }
                const values = payload.values || {};
                payerLinkFrozen = true;
                Object.keys(values).forEach(function (key) {
                    const input = document.getElementById(key);
                    if (!input || input.type === 'date') return;
                    const before = String(input.value || '').trim();
                    const next = values[key] || '';
                    if (before && before !== String(next).trim() && !(key in pdfReplacedValues)) {
                        // A PDF value replaced a link value (DD INS Member ID).
                        pdfReplacedValues[key] = input.value;
                    }
                    input.value = next;
                    const picker = document.getElementById(key + '_picker');
                    if (picker) picker.value = toIsoDate(next);
                    if (!before && String(next).trim()) {
                        pdfFilledKeys.add(key);
                        if (!filledFieldsEditable && input.type === 'text') {
                            lockFilledInput(input);
                        }
                    }
                });
                renderPlanNoteFields(payload.plan_notes || []);
                setPayerPdfNote(payload.pms_payer_notice || '');
                setPatientNote(payload.patient_notice || '');
                updateProcessButton();
                lastReadPdfKey = pdfKey;
                lastReadNetwork = currentNetwork();
                lastReadPlanNotes = payload.plan_notes || [];
                return { ok: true, updated: payload.updated || [], planNotes: payload.plan_notes || [] };
            } catch (err) {
                showStatus('Could not read PDF.', 'error');
                setPayerPdfNote('');
                return { ok: false, updated: [], planNotes: [] };
            }
        }

        async function fillUploadedPdfNow() {
            const pdfInput = document.getElementById('pdf');
            setPatientNote('');
            if (!pdfInput.files.length) {
                renderPlanNoteFields([]);
                clearFieldValidation();
                setPayerPdfNote('');
                return;
            }
            const selected = pdfInput.files[0];
            rememberLinkPayer();
            const nameError = uploadPdfNameError(
                selected.name,
                document.getElementById('patient_name').value,
                payerLinkInput ? payerLinkInput.value : document.getElementById('pms_payer').value
            );
            if (nameError) {
                pdfInput.value = '';
                setPayerPdfNote('');
                showStatus(nameError, 'error');
                return;
            }
            setPreviewLoading(true, 'Filling details…');
            try {
                // A file was just picked: always read it.
                const filled = await fillFromUploadedPdf(true);
                if (!filled.ok) return;
                const notes = filled.planNotes || [];
                if (notes.length) {
                    showStatus(
                        'Enter plan notes in the ' + notes.length + ' highlighted rows. Other frequency text stays as written.',
                        'success'
                    );
                } else if (filled.updated.length) {
                    showStatus('Filled from PDF: ' + filled.updated.join(', '), 'success');
                } else if (document.getElementById('pdf_source').value === 'denticon') {
                    showStatus('Details filled from the PDF.', 'success');
                } else {
                    statusEl.className = 'status';
                    statusEl.textContent = '';
                }
            } finally {
                setPreviewLoading(false);
                if (pdfInput.files.length) {
                    fieldValidationOn = true;
                    const firstInvalid = showFieldValidation();
                    if (firstInvalid) {
                        firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'center' });
                    }
                }
            }
        }

        function clearPdfFilledFields() {
            pdfFilledKeys.forEach(function (key) {
                const input = document.getElementById(key);
                if (!input) return;
                input.value = '';
                if (input.type === 'text') {
                    input.readOnly = false;
                    delete input.dataset.filledLock;
                }
                manualFields.delete(key);
                const picker = document.getElementById(key + '_picker');
                if (picker) {
                    picker.value = '';
                    picker.disabled = false;
                }
            });
            pdfFilledKeys.clear();
            lastReadPdfKey = null;
            lastReadNetwork = '';
            lastReadPlanNotes = [];
            Object.keys(pdfReplacedValues).forEach(function (key) {
                const input = document.getElementById(key);
                if (input) input.value = pdfReplacedValues[key];
                delete pdfReplacedValues[key];
            });
            syncManualFields();
            setPayerPdfNote('');
            setPatientNote('');
            const graftSource = document.getElementById('bone_graft_d7953_source');
            if (graftSource) graftSource.value = '';
            renderPlanNoteFields([]);
            const pdfInput = document.getElementById('pdf');
            if (pdfInput) pdfInput.value = '';
            clearFieldValidation();
            updateProcessButton();
        }

        document.getElementById('pdf_source').addEventListener('change', function () {
            clearPdfFilledFields();
            applySourcePayer(this.value);
            updateRequirementTags();
            updatePdfUploadAllowed();
            const status = document.getElementById('provider_network_status');
            if (status && sourceNeedsNetwork() && !currentNetwork()) {
                status.scrollIntoView({ behavior: 'smooth', block: 'center' });
                status.focus();
            }
        });

        const networkStatusInput = document.getElementById('provider_network_status');
        const NETWORK_STATUS_LABELS = { in: 'In-Network', out: 'Out-of-Network' };
        if (networkStatusInput) {
            // On leaving the field: "in" / "OUT network" -> the standard text.
            networkStatusInput.addEventListener('change', function () {
                if (!sourceNeedsNetwork()) return;
                const label = NETWORK_STATUS_LABELS[currentNetwork()];
                if (label && this.value !== label) this.value = label;
                updatePdfUploadAllowed();
            });
            networkStatusInput.addEventListener('input', function () {
                updatePdfUploadAllowed();
                if (sourceNeedsNetwork() && lastReadNetwork && currentNetwork() !== lastReadNetwork) {
                    // In / Out changed after a read: the values are for the
                    // other network, so clear them and read the PDF again.
                    clearPdfFilledFields();
                    updatePdfUploadAllowed();
                    showStatus('Provider Network Status changed. Upload the PDF again.', 'info');
                }
            });
        }

        document.getElementById('pdf').addEventListener('change', fillUploadedPdfNow);

        document.getElementById('preview-btn').addEventListener('click', async function () {
            setPreviewLoading(true, 'Filling details…');
            try {
                const filled = await fillFromUploadedPdf();
                if (!filled.ok) return;
                showStatus('Building PDF preview…', 'info');
                const blob = await requestPdf('{{ page.path }}/preview');
                if (previewObjectUrl) URL.revokeObjectURL(previewObjectUrl);
                previewObjectUrl = URL.createObjectURL(blob);
                previewFrame.src = previewObjectUrl + '#toolbar=0&navpanes=0';
                previewModal.classList.add('open');
                previewModal.setAttribute('aria-hidden', 'false');
                if (filled.updated.length) {
                    showStatus('Filled from PDF: ' + filled.updated.join(', '), 'success');
                } else {
                    showStatus('Preview ready.', 'success');
                }
            } catch (err) {
                showStatus(err.message || 'Preview failed.', 'error');
            } finally {
                setPreviewLoading(false);
            }
        });

        document.getElementById('preview-close').addEventListener('click', closePreview);
        previewModal.addEventListener('click', function (event) {
            if (event.target === previewModal) closePreview();
        });
        document.addEventListener('keydown', function (event) {
            if (event.key === 'Escape' && previewModal.classList.contains('open')) {
                closePreview();
            }
        });

        // Rows whose limitation is only in the plan notes: their field becomes
        // required and asks for the note.
        function renderPlanNoteFields(notes) {
            const list = Array.isArray(notes) ? notes : [];
            form.querySelectorAll('input[data-plan-note]').forEach(function (input) {
                delete input.dataset.planNote;
                input.removeAttribute('data-ev-field');
                input.placeholder = '';
            });
            list.forEach(function (item) {
                const input = document.getElementById(item.field);
                if (!input) return;
                input.dataset.planNote = '1';
                input.placeholder = 'Enter plan notes';
                if (EV_PLAN_NOTE_FIELDS.indexOf(item.field) !== -1) {
                    input.setAttribute('data-ev-field', '1');
                }
            });
            document.getElementById('plan_note_manifest').value = JSON.stringify(list);
            updateRequirementTags();
            updateProcessButton();
        }

        const manualFields = new Set();
        function syncManualFields() {
            const holder = document.getElementById('manual_fields');
            if (holder) holder.value = JSON.stringify(Array.from(manualFields));
        }
        function markManual(input) {
            if (!input || !input.name) return;
            if (String(input.value || '').trim()) manualFields.add(input.name);
            else manualFields.delete(input.name);
            syncManualFields();
        }

        form.addEventListener('input', function (event) {
            if (event.target && event.target.matches && event.target.matches('input[type="text"]')) {
                markManual(event.target);
                updateProcessButton();
            }
        });
        form.addEventListener('change', function (event) {
            if (event.target && event.target.matches && event.target.matches('input[type="text"]')) {
                markManual(event.target);
                updateProcessButton();
            }
        });

        // Tab goes to the next field the user can type in. Once a PDF was read it
        // goes to the next empty one. Shift+Tab goes back to any editable field,
        // so an entry that was just typed can be corrected.
        function tabTarget(from, back) {
            const emptyOnly = !back && Boolean(lastReadPdfKey);
            const side = back ? Node.DOCUMENT_POSITION_PRECEDING : Node.DOCUMENT_POSITION_FOLLOWING;
            const fields = Array.prototype.filter.call(
                form.querySelectorAll('input[type="text"]'),
                function (input) {
                    if (input.readOnly || input.disabled) return false;
                    if (!(from.compareDocumentPosition(input) & side)) return false;
                    return !emptyOnly || String(input.value || '').trim() === '';
                }
            );
            if (back) return fields[fields.length - 1] || null;
            return fields[0] || document.getElementById('preview-btn');
        }
        form.addEventListener('keydown', function (event) {
            if (event.key !== 'Tab' || event.ctrlKey || event.altKey || event.metaKey) return;
            const from = event.target;
            const fromPdf = from.id === 'pdf' && lastReadPdfKey && !event.shiftKey;
            if (!fromPdf && !from.matches('input[type="text"]')) return;
            const target = tabTarget(from, event.shiftKey);
            if (!target || target.disabled) return;
            event.preventDefault();
            target.focus();
            if (target.select) target.select();
        });

        function rejectIncomplete(scope) {
            validationScope = scope || 'bv';
            fieldValidationOn = true;
            updateProcessButton();
            const firstInvalid = showFieldValidation(validationScope);
            if (firstInvalid) {
                firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'center' });
            }
            showStatus(
                validationScope === 'ev'
                    ? 'Fill every field marked "EV required" before processing.'
                    : 'Fill every highlighted field before processing.',
                'error'
            );
        }

        async function downloadFile(url, kind) {
            showStatus('Creating ' + kind + '…', 'info');
            const blob = await requestPdf(url);
            const objectUrl = URL.createObjectURL(blob);
            const link = document.createElement('a');
            link.href = objectUrl;
            link.download = blob.fileName;
            document.body.appendChild(link);
            link.click();
            link.remove();
            URL.revokeObjectURL(objectUrl);
            showStatus(kind + ' downloaded.', 'success');
        }

        async function downloadPlanBuild() {
            setPreviewLoading(true, 'Creating plan build file…');
            try {
                const filled = await fillFromUploadedPdf();
                if (!filled.ok) return;
                await downloadFile('{{ page.path }}/plan-build', 'Plan build file');
            } catch (err) {
                showStatus(err.message || 'Download failed.', 'error');
            } finally {
                setPreviewLoading(false);
            }
        }

        async function processForm(url, loadingMessage, scope) {
            validationScope = scope || 'bv';
            if (!textFieldsAreFilled(validationScope)) {
                rejectIncomplete(validationScope);
                return;
            }
            setPreviewLoading(true, loadingMessage);
            try {
                const filled = await fillFromUploadedPdf();
                if (!filled.ok) return;
                if (!textFieldsAreFilled(validationScope)) {
                    rejectIncomplete(validationScope);
                    return;
                }
                await downloadFile(url, 'PDF');
            } catch (err) {
                showStatus(err.message || 'Process failed.', 'error');
            } finally {
                setPreviewLoading(false);
            }
        }

        form.addEventListener('submit', function (event) {
            event.preventDefault();
            processForm('{{ page.path }}/process', 'Processing BV form…', 'bv');
        });
        document.getElementById('process-ev-btn').addEventListener('click', function () {
            processForm('{{ page.path }}/process-ev', 'Processing EV form…', 'ev');
        });
        document.getElementById('plan-build-btn').addEventListener('click', downloadPlanBuild);

        // Date Verified defaults to today in the user's own time zone (the
        // server may run in UTC). It stays editable and is not a manual entry
        // unless the user changes it.
        (function defaultDateVerified() {
            const input = document.getElementById('date_verified');
            if (!input || String(input.value || '').trim()) return;
            const now = new Date();
            const mm = String(now.getMonth() + 1).padStart(2, '0');
            const dd = String(now.getDate()).padStart(2, '0');
            const yyyy = String(now.getFullYear());
            input.value = mm + '/' + dd + '/' + yyyy;
            const picker = document.getElementById('date_verified_picker');
            if (picker) picker.value = yyyy + '-' + mm + '-' + dd;
        })();

        updateProcessButton();
        form.querySelectorAll('input[readonly]').forEach(lockFilledInput);
        document.getElementById('edit-filled-btn').addEventListener('click', unlockFilledFields);
    </script>
</body>
</html>
"""


def render_page(values, error="", page=None):
    from flask import render_template_string

    page = page or IMAGEN_PAGE
    mapped = {source: mapped_pdf_source(source) for source, _label in page.choices}
    return render_template_string(
        PAGE_TEMPLATE,
        form_layout=FORM_LAYOUT,
        field_labels=dict(_FILL_FIELDS),
        page=page,
        pdf_sources=page.choices,
        optional_field_keys=PDF_ONLY_FIELD_KEYS,
        date_fields=DATE_FIELD_KEYS,
        ev_field_keys=EV_FORM_FIELD_KEYS,
        dd_ins_ev_field_keys=list(DD_INS_EV_FORM_FIELD_KEYS),
        dd_toolkit_ev_field_keys=list(DD_TOOLKIT_EV_FORM_FIELD_KEYS),
        network_pdf_sources=[
            source for source in mapped if mapped_source_needs_network(source)
        ],
        mapped_source_ev_field_keys={
            source: list(mapped_ev_field_keys(mapping))
            for source, mapping in mapped.items()
            if mapping
        },
        pdf_source_payers={
            source: PDF_SOURCE_PAYERS[source] for source in mapped if source in PDF_SOURCE_PAYERS
        },
        ev_plan_note_fields=list(EV_PLAN_NOTE_FIELD_KEYS),
        placeholders={},
        date_input_value=_to_date_input_value,
        values=values or {},
        error=error or "",
    )
