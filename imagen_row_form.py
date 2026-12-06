"""Imagen allocation row form: URL params, PDF fill-in, and output PDF."""

import io
import os
import re
import tempfile
from datetime import datetime, timedelta

from urllib.parse import unquote_plus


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
    ("coordination_of_benefits", "Coordination of Benefits"),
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
        "deductible_applies_to",
        "Deductible Applies to: Prev/Basic/Major/Ortho",
    ),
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
    ("missing_tooth_clause", "Missing Tooth Clause? Y/N"),
    ("waiting_periods", "Waiting Periods? Y/N – Which procedures?"),
)
# Written straight into the PDF. Not shown as form inputs.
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
    ("ortho_age_limits", "Age Limits"),
    ("ortho_lifetime_max", "Ortho Lifetime Max"),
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
    ("fmx_pano_shared_freq", "FMX/Pano Shared freq? Yes/No"),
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
EV_FIELD_SECTIONS = (
    ("Required from Link", FORM_FIELDS),
    ("Personal Information", PERSONAL_DETAIL_FORM_FIELDS),
    ("Benefit Breakdown", BENEFIT_DETAIL_FORM_FIELDS),
    ("Coverage", COVERAGE_DETAIL_FORM_FIELDS),
    ("Frequencies", EV_FREQUENCY_FORM_FIELDS),
    ("Verification", EV_VERIFICATION_FORM_FIELDS),
)
BV_FIELD_SECTIONS = (
    ("Frequencies", BV_FREQUENCY_FORM_FIELDS),
    ("Orthodontics", ORTHO_DETAIL_FORM_FIELDS),
    ("History", BV_HISTORY_FORM_FIELDS),
)
# History is typed on the form. PDF notes and labels must not fill these.
HISTORY_MANUAL_FIELD_KEYS = tuple(key for key, _label in DETAIL_FORM_FIELDS)

OPTIONAL_FIELD_SECTIONS = (
    ("Personal Information", PERSONAL_DETAIL_FORM_FIELDS),
    ("Benefit Breakdown", BENEFIT_DETAIL_FORM_FIELDS),
    ("Coverage", COVERAGE_DETAIL_FORM_FIELDS),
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
    "fmx_pano_shared_freq",
    "age_limit_fluoride",
    "age_limit_sealants",
    "verified_by",
    "date_verified",
)
EV_PLAN_NOTE_FIELD_KEYS = (
    "limited_exams_limitations",
    "fluoride_d1206_limitations",
    "sealants_limitations",
)
ALL_FORM_FIELD_KEYS = FORM_FIELD_KEYS + OPTIONAL_FORM_FIELD_KEYS + PDF_ONLY_FIELD_KEYS
_FILL_FIELDS = FORM_FIELDS + OPTIONAL_FORM_FIELDS + PDF_ONLY_FIELDS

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


def output_pdf_download_name(values, variant="bv"):
    """patient-payer-patient id-BV/EV, so two users do not save the same file."""
    values = values or {}
    pieces = [
        _download_name_part(values.get("patient_name")),
        _download_name_part(values.get("pms_payer")),
        _download_name_part(values.get("pms_patient_id"), drop_hyphens=True),
    ]
    pieces = [piece for piece in pieces if piece]
    ev = str(variant or "bv").lower() == "ev"
    if pieces:
        return "-".join(pieces) + f"-{'EV' if ev else 'BV'}.pdf"
    return "imagen-row-ev.pdf" if ev else "imagen-row.pdf"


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
                page_word_lists.append(page.extract_words() or [])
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


def _carrier_column_values(page_word_lists):
    """Carrier column: skip the first two lines, then split address and phone.

    The last line, when it is a phone number, is returned on its own. The
    insurance company name comes from the PMS payer, not this column.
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
        if address or phone:
            return {
                "insurance_mailing_address": address,
                "carrier_phone": phone,
            }
    return {}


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
    r"^waiting\s+period\s+applies\s*:?\s*(.*)$",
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
    """Note text for Waiting Period Applies: under Benefit Plan Notes."""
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
    if not found.get("group_number"):
        group_no = _group_no_from_words(words)
        if group_no:
            found["group_number"] = group_no
    carrier_values = _carrier_column_values(page_word_lists)
    if carrier_values.get("insurance_mailing_address"):
        found["insurance_mailing_address"] = carrier_values["insurance_mailing_address"]
    if carrier_values.get("carrier_phone"):
        found["carrier_phone"] = carrier_values["carrier_phone"]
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
        elif extracted and key not in HISTORY_MANUAL_FIELD_KEYS:
            filled[key] = extracted
            updates[key] = extracted
        else:
            filled[key] = ""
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


def missing_ev_fields(values):
    """Labels for one-page EV inputs that are still blank."""
    labels = dict(FORM_FIELDS + OPTIONAL_FORM_FIELDS)
    values = values or {}
    return [
        labels.get(key, key)
        for key in EV_FORM_FIELD_KEYS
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
    """Field keys typed on the form. History is always typed."""
    raw = (values or {}).get("_manual_fields") or []
    if isinstance(raw, str):
        raw = [raw]
    keys = set()
    if isinstance(raw, (list, tuple, set)):
        keys = {str(item).strip() for item in raw if str(item).strip()}
    keys.update(HISTORY_MANUAL_FIELD_KEYS)
    return keys


def build_output_pdf_bytes(values, variant="bv"):
    """Build bordered Imagen form PDF (label + value / Percentage + Limitations).

    variant "ev" stops after Age Limit on Sealants and then adds Verified By
    and Date Verified.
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
        if not text or text == "Not Covered" or text.endswith("%"):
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
        label_value_row("Coordination of Benefits", key="coordination_of_benefits"),
    ]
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
        label_value_row(
            "Deductible Applies to: Prev/Basic/Major/Ortho",
            key="deductible_applies_to",
            ),
        label_value_row(
            "Does Max Apply to Preventative",
            key="preventative_subject_to_annual_max",
            ),
    ]
    coverage_rows = [
        section_header("Coverage Percentage & Limitations"),
        label_value_row("Preventative", key="preventative"),
        label_value_row("Basic", key="basic"),
        label_value_row("Major", key="major"),
        label_value_row("Endo", key="endo"),
        label_value_row("Perio", key="perio"),
        label_value_row("Oral Surgery", key="oral_surgery"),
        label_value_row(
            "Missing Tooth Clause? Y/N Notes",
            key="missing_tooth_clause",
        ),
        label_value_row(
            "Waiting Periods? Y/N – Which procedures?",
            key="waiting_periods",
            ),
    ]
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
        frequencies_rows = frequencies_rows[:13]
        frequencies_rows.append([cell("Verified By"), value_cell("verified_by"), ""])
        frequencies_rows.append([cell("Date Verified"), value_cell("date_verified"), ""])
        orthodontics_rows = []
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
            frequencies_start + 5,  # FMX/Pano Shared freq? Yes/No
            frequencies_start + 10,  # Age Limit on Fluoride?
            frequencies_start + 12,  # Age Limit on Sealants
            frequencies_start + 13,  # Verified By
            frequencies_start + 14,  # Date Verified
        ]
        frequencies_full_span_rows = []
        history_value_span_rows = []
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
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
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
    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()


PAGE_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Imagen Row Form</title>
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
        .form-grid {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 14px 28px;
            align-items: start;
        }
        .form-section-title {
            grid-column: 1 / -1;
            margin: 18px 0 0;
            padding-top: 8px;
            border-top: 1px solid #e8eaf6;
            font-size: 1.05em;
            color: #3949ab;
        }
        .form-section-title:first-child {
            border-top: none;
            padding-top: 0;
            margin-top: 0;
        }
        .form-group { margin-bottom: 0; }
        label { display: block; font-weight: 600; margin-bottom: 6px; font-size: 0.92em; }
        input[type="text"], input[type="date"], input[type="file"] {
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
        .field-error {
            margin: 6px 0 0;
            color: #b71c1c;
            font-size: 0.85em;
        }
        .field-error.ev-question {
            color: #8a6a00;
        }
        .date-field {
            position: relative;
            display: flex;
            align-items: center;
            border: 2px solid #ddd;
            border-radius: 8px;
            background: white;
        }
        .date-field:focus-within { border-color: #667eea; }
        .date-field input[type="text"] {
            flex: 1;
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
        .form-footer {
            grid-column: 1 / -1;
            margin-top: 8px;
        }
        .requirement-block {
            grid-column: 1 / -1;
            padding: 16px 16px 8px;
            border-radius: 12px;
        }
        .requirement-block.ev-block {
            border: 1px solid #e6d3a1;
            background: #fffdf6;
        }
        .requirement-block.bv-block {
            margin-top: 18px;
            border: 1px solid #f3c1c1;
            background: #fffafa;
        }
        .requirement-heading {
            margin: 0 0 4px;
            font-size: 1.2em;
        }
        .ev-block .requirement-heading { color: #8a6a00; }
        .bv-block .requirement-heading { color: #b71c1c; }
        .requirement-note {
            margin: 0 0 12px;
            color: #666;
            font-size: 0.92em;
        }
        .plan-note-fields {
            grid-column: 1 / -1;
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 14px 28px;
            margin-top: 8px;
        }
        .plan-note-fields:empty { display: none; }
        .plan-note-fields .form-section-title {
            border-top: none;
            margin-top: 0;
            padding-top: 12px;
        }
        .plan-note-fields .section-note {
            grid-column: 1 / -1;
            margin: 4px 0 2px;
            color: #666;
            font-size: 0.92em;
        }
        .actions { display: flex; gap: 10px; flex-wrap: wrap; margin-top: 8px; }
        @media (max-width: 980px) {
            .form-grid, .plan-note-fields { grid-template-columns: 1fr; }
        }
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
            margin: 0 0 16px;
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
        .upload-box {
            border: 2px dashed #c5cae9;
            border-radius: 10px;
            padding: 16px;
            margin: 20px 0 12px;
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
        <input type="text" id="{{ key }}" name="{{ key }}" placeholder="MM/DD/YYYY" maxlength="10" inputmode="numeric" value="{{ current }}" autocomplete="off"{% if current %} readonly{% endif %}{% if key in ev_field_keys %} data-ev-field="1"{% endif %}>
        <input type="date" id="{{ key }}_picker" aria-label="Choose date" value="{{ date_input_value(current) }}"{% if current %} disabled{% endif %}>
    </div>
    {% else %}
    <input type="text" id="{{ key }}" name="{{ key }}" placeholder="{{ placeholders.get(key, '') }}" value="{{ current }}"{% if current %} readonly{% endif %}{% if key in ev_field_keys %} data-ev-field="1"{% endif %}>
    {% endif %}
    {% endmacro %}
    <div class="sidebar">
        <div class="sidebar-header">
            <h1>Excel Tools</h1>
            <p>Automation Suite</p>
        </div>
        <div class="menu-group-header">Imagen Allocation Automation</div>
        <div class="menu-item" onclick="window.location.href='/comparison'">Comparison Tool</div>
        <div class="menu-item active">Imagen Row Form</div>
    </div>
    <div class="main-content">
        <div class="section">
            <h2>Imagen Row Form</h2>
            <p class="hint">Values from the allocation Link fill in automatically. Upload a PDF to fill matching fields. A text field is added only when an output-PDF row says “Other - See plan notes” and that note is not already in the PDF. Preview fills the other matching fields and opens the PDF.</p>
            <form id="imagen-row-form">
                <div class="form-toolbar">
                    <button type="button" class="secondary" id="edit-filled-btn">Edit filled fields</button>
                </div>
                {% for key, label in pdf_only_fields %}
                <input type="hidden" id="{{ key }}" name="{{ key }}" value="{{ values.get(key, '') }}">
                {% endfor %}
                <input type="hidden" id="bone_graft_d7953_source" name="bone_graft_d7953_source" value="{{ values.get('bone_graft_d7953_source', '') }}">
                <div class="form-grid">
                    <section class="requirement-block ev-block">
                        <h3 class="requirement-heading">EV Required</h3>
                        <p class="requirement-note">Required for Process EV Form and Process BV form.</p>
                        <div class="form-grid">
                            {% for section_title, section_fields in ev_sections %}
                            <h3 class="form-section-title">{{ section_title }}</h3>
                            {% for key, label in section_fields %}
                            <div class="form-group">
                                <label for="{{ key }}">{{ label }}</label>
                                {{ field_input(key) }}
                            </div>
                            {% endfor %}
                            {% endfor %}
                            <div id="ev-plan-note-fields" class="plan-note-fields"></div>
                        </div>
                    </section>
                    <section class="requirement-block bv-block">
                        <h3 class="requirement-heading">BV Required</h3>
                        <p class="requirement-note">Required for Process BV form.</p>
                        <div class="form-grid">
                            {% for section_title, section_fields in bv_sections %}
                            <h3 class="form-section-title">{{ section_title }}</h3>
                            {% for key, label in section_fields %}
                            <div class="form-group">
                                <label for="{{ key }}">{{ label }}</label>
                                {{ field_input(key) }}
                            </div>
                            {% endfor %}
                            {% endfor %}
                            <div id="bv-plan-note-fields" class="plan-note-fields"></div>
                        </div>
                    </section>
                    <input type="hidden" id="plan_note_manifest" name="plan_note_manifest" value="[]">
                    <input type="hidden" id="manual_fields" name="manual_fields" value="[]">
                    <div class="form-footer">
                        <div class="upload-box">
                            <div class="form-group" style="margin-bottom: 0;">
                                <label for="pdf">Upload PDF</label>
                                <input type="file" id="pdf" name="pdf" accept="application/pdf,.pdf">
                            </div>
                        </div>
                    </div>
                    <div class="form-footer">
                        <div id="status" class="status" role="status"></div>
                        <div class="actions">
                            <button type="button" class="secondary" id="preview-btn">Preview</button>
                            <button type="submit" id="process-btn" disabled>Process BV form</button>
                            <button type="button" id="process-ev-btn" disabled>Process EV Form</button>
                        </div>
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

        function textFieldsAreFilled(scope) {
            const fields = fieldsForScope(scope || 'bv');
            if (!fields.length) return false;
            return Array.prototype.every.call(fields, function (input) {
                return String(input.value || '').trim() !== '';
            });
        }

        function updateProcessButton() {
            const loading = previewLoader && previewLoader.classList.contains('open');
            const bvButton = document.getElementById('process-btn');
            const evButton = document.getElementById('process-ev-btn');
            if (bvButton) bvButton.disabled = loading || !textFieldsAreFilled('bv');
            if (evButton) evButton.disabled = loading || !textFieldsAreFilled('ev');
            if (fieldValidationOn) showFieldValidation(validationScope);
        }

        let fieldValidationOn = false;

        function showFieldValidation(scope) {
            const active = scope || validationScope || 'bv';
            let firstInvalid = null;
            form.querySelectorAll('input[type="text"]').forEach(function (input) {
                const evField = input.hasAttribute('data-ev-field');
                const inScope = active !== 'ev' || evField;
                const empty = inScope && String(input.value || '').trim() === '';
                const group = input.closest('.form-group');
                const dateWrap = input.closest('.date-field');
                input.classList.toggle('field-invalid', empty && !dateWrap && !evField);
                input.classList.toggle('field-invalid-ev', empty && !dateWrap && evField);
                if (dateWrap) {
                    dateWrap.classList.toggle('field-invalid', empty && !evField);
                    dateWrap.classList.toggle('field-invalid-ev', empty && evField);
                }
                if (!group) return;
                let message = group.querySelector('.field-error');
                if (!empty) {
                    if (message) message.remove();
                    return;
                }
                if (!message) {
                    message = document.createElement('p');
                    message.className = 'field-error';
                    group.appendChild(message);
                }
                message.classList.toggle('ev-question', evField);
                message.textContent = evField ? 'This is EV Question' : 'This is BV Question';
                if (!firstInvalid) firstInvalid = group;
            });
            return firstInvalid;
        }

        function clearFieldValidation() {
            fieldValidationOn = false;
            form.querySelectorAll('.field-error').forEach(function (message) {
                message.remove();
            });
            form.querySelectorAll('.field-invalid, .field-invalid-ev').forEach(function (input) {
                input.classList.remove('field-invalid');
                input.classList.remove('field-invalid-ev');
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
            return res.blob();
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

        async function fillFromUploadedPdf() {
            const pdfInput = document.getElementById('pdf');
            if (!pdfInput.files.length) {
                renderPlanNoteFields([]);
                return { ok: true, updated: [], planNotes: [] };
            }
            const data = new FormData(form);
            data.set('pdf', pdfInput.files[0]);
            showStatus('Reading PDF…', 'info');
            try {
                const res = await fetch('/imagen-row/extract-pdf', { method: 'POST', body: data });
                const payload = await res.json();
                if (!res.ok) {
                    showStatus(payload.error || 'Could not read PDF.', 'error');
                    return { ok: false, updated: [], planNotes: [] };
                }
                const values = payload.values || {};
                const wasEmpty = {};
                form.querySelectorAll('input[type="text"]').forEach(function (input) {
                    if (!String(input.value || '').trim()) wasEmpty[input.id] = true;
                });
                Object.keys(values).forEach(function (key) {
                    const input = document.getElementById(key);
                    if (!input) return;
                    const next = values[key] || '';
                    if (input.type === 'date') return;
                    input.value = next;
                    const picker = document.getElementById(key + '_picker');
                    if (picker) picker.value = toIsoDate(next);
                    if (!filledFieldsEditable && wasEmpty[key] && String(next).trim()) {
                        lockFilledInput(input);
                    }
                });
                renderPlanNoteFields(payload.plan_notes || []);
                updateProcessButton();
                return { ok: true, updated: payload.updated || [], planNotes: payload.plan_notes || [] };
            } catch (err) {
                showStatus('Could not read PDF.', 'error');
                return { ok: false, updated: [], planNotes: [] };
            }
        }

        async function fillUploadedPdfNow() {
            const pdfInput = document.getElementById('pdf');
            if (!pdfInput.files.length) {
                renderPlanNoteFields([]);
                clearFieldValidation();
                return;
            }
            const selected = pdfInput.files[0];
            const nameError = uploadPdfNameError(
                selected.name,
                document.getElementById('patient_name').value,
                document.getElementById('pms_payer').value
            );
            if (nameError) {
                pdfInput.value = '';
                showStatus(nameError, 'error');
                return;
            }
            setPreviewLoading(true, 'Filling details…');
            try {
                const filled = await fillFromUploadedPdf();
                if (!filled.ok) return;
                const notes = filled.planNotes || [];
                if (notes.length) {
                    showStatus(
                        'Enter plan notes for ' + notes.length + ' categories. Other frequency text stays as written.',
                        'success'
                    );
                } else if (filled.updated.length) {
                    showStatus('Filled from PDF: ' + filled.updated.join(', '), 'success');
                } else {
                    showStatus('Details filled from the PDF.', 'success');
                }
            } finally {
                setPreviewLoading(false);
                if (pdfInput.files.length) {
                    fieldValidationOn = true;
                    const firstInvalid = showFieldValidation();
                    if (firstInvalid) {
                        firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                    }
                }
            }
        }

        document.getElementById('pdf').addEventListener('change', fillUploadedPdfNow);

        document.getElementById('preview-btn').addEventListener('click', async function () {
            setPreviewLoading(true, 'Filling details…');
            try {
                const filled = await fillFromUploadedPdf();
                if (!filled.ok) return;
                showStatus('Building PDF preview…', 'info');
                const blob = await requestPdf('/imagen-row/preview');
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

        function renderPlanNoteFields(notes) {
            const evHost = document.getElementById('ev-plan-note-fields');
            const bvHost = document.getElementById('bv-plan-note-fields');
            const manifest = document.getElementById('plan_note_manifest');
            const kept = {};
            [evHost, bvHost].forEach(function (host) {
                if (!host) return;
                host.querySelectorAll('input[type="text"]').forEach(function (input) {
                    kept[input.name] = input.value;
                });
                host.innerHTML = '';
            });
            const list = Array.isArray(notes) ? notes : [];
            if (!list.length) {
                manifest.value = '[]';
                updateProcessButton();
                return;
            }
            function fillHost(host, items, titleText) {
                if (!host || !items.length) return;
                const title = document.createElement('h3');
                title.className = 'form-section-title';
                title.textContent = titleText;
                host.appendChild(title);
                const note = document.createElement('p');
                note.className = 'section-note';
                note.textContent = 'Type the limitation for each row.';
                host.appendChild(note);
                items.forEach(function (item) {
                    const hidden = document.getElementById(item.field);
                    if (hidden && hidden.type === 'hidden') hidden.remove();
                    const group = document.createElement('div');
                    group.className = 'form-group';
                    const label = document.createElement('label');
                    label.htmlFor = item.field;
                    label.textContent = item.label;
                    const input = document.createElement('input');
                    input.type = 'text';
                    input.id = item.field;
                    input.name = item.field;
                    input.placeholder = 'Enter plan notes';
                    input.value = kept[item.field] || '';
                    if (EV_PLAN_NOTE_FIELDS.indexOf(item.field) !== -1) {
                        input.setAttribute('data-ev-field', '1');
                    }
                    group.appendChild(label);
                    group.appendChild(input);
                    host.appendChild(group);
                });
            }
            fillHost(
                evHost,
                list.filter(function (item) {
                    return EV_PLAN_NOTE_FIELDS.indexOf(item.field) !== -1;
                }),
                'Plan notes'
            );
            fillHost(
                bvHost,
                list.filter(function (item) {
                    return EV_PLAN_NOTE_FIELDS.indexOf(item.field) === -1;
                }),
                'Plan notes'
            );
            manifest.value = JSON.stringify(list);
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

        function rejectIncomplete(scope) {
            validationScope = scope || 'bv';
            fieldValidationOn = true;
            updateProcessButton();
            const firstInvalid = showFieldValidation(validationScope);
            if (firstInvalid) {
                firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            }
            showStatus(
                validationScope === 'ev'
                    ? 'Fill every field on the EV form before processing.'
                    : 'Fill every text field before processing.',
                'error'
            );
        }

        function outputPdfName(variant) {
            function part(id, dropHyphens) {
                var input = document.getElementById(id);
                var text = String(input && input.value || '')
                    .replace(/[\\\\/:*?"<>|]/g, '')
                    .replace(/\\s+/g, ' ')
                    .trim();
                if (dropHyphens) text = text.replace(/[-–—]/g, '');
                return text;
            }
            var pieces = [part('patient_name'), part('pms_payer'), part('pms_patient_id', true)].filter(function (item) {
                return item;
            });
            if (!pieces.length) return variant === 'ev' ? 'imagen-row-ev.pdf' : 'imagen-row.pdf';
            return pieces.join('-') + (variant === 'ev' ? '-EV.pdf' : '-BV.pdf');
        }

        async function processForm(url, downloadName, loadingMessage, scope) {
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
                showStatus('Creating PDF…', 'info');
                const blob = await requestPdf(url);
                const objectUrl = URL.createObjectURL(blob);
                const link = document.createElement('a');
                link.href = objectUrl;
                link.download = downloadName;
                document.body.appendChild(link);
                link.click();
                link.remove();
                URL.revokeObjectURL(objectUrl);
                showStatus('PDF downloaded.', 'success');
            } catch (err) {
                showStatus(err.message || 'Process failed.', 'error');
            } finally {
                setPreviewLoading(false);
            }
        }

        form.addEventListener('submit', function (event) {
            event.preventDefault();
            processForm('/imagen-row/process', outputPdfName('bv'), 'Processing BV form…', 'bv');
        });
        document.getElementById('process-ev-btn').addEventListener('click', function () {
            processForm('/imagen-row/process-ev', outputPdfName('ev'), 'Processing EV form…', 'ev');
        });

        updateProcessButton();
        form.querySelectorAll('input[readonly]').forEach(lockFilledInput);
        document.getElementById('edit-filled-btn').addEventListener('click', unlockFilledFields);
    </script>
</body>
</html>
"""


def render_page(values, error=""):
    from flask import render_template_string

    return render_template_string(
        PAGE_TEMPLATE,
        ev_sections=EV_FIELD_SECTIONS,
        bv_sections=BV_FIELD_SECTIONS,
        pdf_only_fields=PDF_ONLY_FIELDS,
        date_fields=DATE_FIELD_KEYS,
        ev_field_keys=EV_FORM_FIELD_KEYS,
        ev_plan_note_fields=list(EV_PLAN_NOTE_FIELD_KEYS),
        placeholders={},
        date_input_value=_to_date_input_value,
        values=values or {},
        error=error or "",
    )
