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
)

# Optional fields (form + PDF only; not allocation URL contract).
PERSONAL_DETAIL_FORM_FIELDS = (
    ("insurance_mailing_address", "Insurance Mailing Address"),
    ("insurance_company_phone", "Insurance Company/Phone #"),
    ("payer_id", "Payer ID #"),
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
    ("individual_deductible_met", "Individual Deductible Met"),
    ("family_deductible_met", "Family Deductible Met"),
    (
        "deductible_applies_to",
        "Deductible Applies to: Prev/Basic/Major/Ortho",
    ),
    (
        "preventative_subject_to_annual_max",
        "Preventative/Diagnostic Subject to Annual Max? Yes/No",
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
    ("fmx_pano_frequency", "FMX/Pano Frequency (D0210/D0330)"),
    ("fmx_pano_frequency_limitations", "FMX/Pano Frequency (D0210/D0330) Limitations"),
    ("pas_d0220", "D0220: PAs"),
    ("pas_d0220_limitations", "D0220: PAs Limitations"),
    ("bitewings_d0274", "Bitewings (D0274)"),
    ("bitewings_d0274_limitations", "Bitewings (D0274) Limitations"),
    ("prophy_coverage", "Prophy (D1120 or D1110)"),
    ("fluoride_d1206", "Fluoride (D1206)"),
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
# Known verification rows. Any other category from an uploaded PDF still
# gets its own note field; these only choose where that note is written.
_PLAN_NOTE_TARGETS = {
    "diagnostic: limited exam": (
        "limited_exams_limitations",
        "Limited Exams (D0140) Limitations",
    ),
    "preventive: fluoride": (
        "fluoride_d1206_limitations",
        "Fluoride (D1206) Limitations",
    ),
    "preventive: sealant": (
        "sealants_limitations",
        "Sealants (D1351) Limitations",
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
FREQUENCY_DETAIL_FORM_FIELDS = (
    ("age_limit_fluoride", "Age Limit on Fluoride?"),
    ("age_limit_sealants", "Age Limit on Sealants"),
    ("fmx_pano_shared_freq", "FMX/Pano Shared freq? Yes/No"),
    ("perm_molars_only", "Perm Molars only?"),
    (
        "downgrades_posterior_composites",
        "Downgrades on Posterior Composites? Yes/No",
    ),
    ("crowns_downgrade", "Crowns Downgrade:"),
    ("paid_at_prep_or_seat", "Paid at Prep or Seat Date?"),
    (
        "frequency_d4910_d1110",
        "Frequency of D4910 combined with D1110?",
    ),
    ("quads_allowed_one_day", "How many quads allowed in one day?"),
)
ORTHO_DETAIL_FORM_FIELDS = (
    ("ortho_ltm_remaining", "Ortho LTM Remaining"),
)
DETAIL_FORM_FIELDS = (
    ("exam", "Exam"),
    ("prophy", "Prophy"),
    ("bitewings", "Bitewings"),
    ("fluoride", "Fluoride"),
    ("pano_fmx", "Pano/ FMX"),
    ("verified_by", "Verified By"),
    ("date_verified", "Date Verified"),
)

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
}


def has_form_query(args):
    return any(str(args.get(key) or "").strip() for key in FORM_FIELD_KEYS)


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


DATE_FIELD_KEYS = ("effective_date_of_plan", "date_verified")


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
    return values


def _clean_extracted(value):
    text = str(value or "").strip()
    text = re.sub(r"\s+", " ", text)
    return text.strip(" |,-")


# Extra PDF labels for the same form column. Longer / more specific labels first.
_PDF_LABEL_ALIASES = {
    "group_number": ("Group Number", "Group No"),
    "missing_tooth_clause": (
        "Missing Tooth Clause? Y/N Notes",
        "Missing Tooth Clause? Y/N",
        "Missing Tooth Clause",
    ),
    "pano_fmx": ("Pano/ FMX", "Pano/FMX", "Pano / FMX"),
    "preventative_subject_to_annual_max": (
        "Preventative/Diagnostic Subject to Annual Max? Yes/No",
    ),
    # Filled from the Coverage table, not a "Preventative:" label. An empty
    # alias keeps "Preventative/Diagnostic Subject..." from matching this field.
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
        # Longest label first so "Individual Deductible Met" wins over shorter text.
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
    collecting = False
    waived_x0 = None
    categories = []
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and "waived" in tokens:
                collecting = True
                ded = next(
                    (word for word in row if _word_token(word) == "ded"),
                    None,
                )
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
                waived_x0 = float(anchor.get("x0", 0))
                continue
            if not collecting or waived_x0 is None:
                continue
            # The Code table header also says Frequency and Limitation.
            # The section break under it does not have a Waived column.
            if (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            ):
                return ", ".join(categories)
            flags = [
                word
                for word in row
                if _word_token(word) in {"yes", "no"}
                and waived_x0 - 4 <= float(word.get("x0", 0)) <= waived_x0 + 30
            ]
            if not flags:
                continue
            flags.sort(key=lambda word: float(word.get("x0", 0)))
            if _word_token(flags[0]) != "no":
                continue
            category_words = [
                word
                for word in row
                if float(word.get("x0", 0)) < waived_x0 - 6
            ]
            category_words.sort(key=lambda word: float(word.get("x0", 0)))
            name = _clean_extracted(
                " ".join(str(word.get("text") or "").strip() for word in category_words)
            )
            if not name or _PROCEDURE_CODE_ROW.match(name):
                continue
            categories.append(name)
    return ", ".join(categories)


def _coverage_percent_for_category(page_word_lists, category):
    """%Coverage on the Coverage row whose Category matches exactly."""
    target = str(category or "").strip().lower()
    if not target:
        return ""
    collecting = False
    waived_x0 = None
    coverage_x0 = None
    coverage_x1 = None
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and "waived" in tokens:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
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
            if (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            ):
                return ""
            flags = [
                word
                for word in row
                if _word_token(word) in {"yes", "no"}
                and waived_x0 - 4 <= float(word.get("x0", 0)) <= waived_x0 + 30
            ]
            if not flags:
                continue
            category_words = [
                word
                for word in row
                if float(word.get("x0", 0)) < waived_x0 - 6
            ]
            category_words.sort(key=lambda word: float(word.get("x0", 0)))
            name = _clean_extracted(
                " ".join(str(word.get("text") or "").strip() for word in category_words)
            )
            if name.lower() != target:
                continue
            right_edge = coverage_x1 if coverage_x1 is not None else coverage_x0 + 50
            amounts = [
                word
                for word in row
                if coverage_x0 - 8 <= float(word.get("x0", 0)) < right_edge - 2
            ]
            amounts.sort(key=lambda word: float(word.get("x0", 0)))
            if amounts:
                return _clean_extracted(str(amounts[0].get("text") or ""))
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
    collecting = False
    waived_x0 = None
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and "waived" in tokens:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
                waived_x0 = float(anchor.get("x0", 0))
                continue
            if not collecting or waived_x0 is None:
                continue
            if (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            ):
                return ""
            flag = _row_waived_flag(row, waived_x0)
            if not flag:
                continue
            if _row_category_name(row, waived_x0).lower() != target:
                continue
            return flag
    return ""


def _ortho_deductible_text(page_word_lists):
    """Ortho Deductible label when Orthodontics Ded. Waived is NO."""
    if _deductible_waived_for_category(page_word_lists, "Orthodontics") == "no":
        return "Deductible Apply"
    return ""


def _is_coverage_footer_row(row):
    tokens = {_word_token(word) for word in row}
    if tokens & {"printed", "planetdds", "page"}:
        return True
    blob = " ".join(str(word.get("text") or "") for word in row)
    return bool(re.search(r"\(c\)|©", blob))


def _coverage_frequencies(page_word_lists):
    """(category, Frequency Limitation text) for each Coverage category row."""
    collecting = False
    waived_x0 = None
    frequency_x0 = None
    frequency_x1 = None
    current_name = None
    parts = []
    found = []

    def close_current():
        nonlocal current_name, parts
        if not current_name:
            return
        found.append((current_name, _clean_extracted(" ".join(parts))))
        current_name = None
        parts = []

    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and "waived" in tokens:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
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
            # The procedure-code table repeats Frequency in its header. Close
            # the category above it so those header words are not appended.
            code_header = (
                "code" in tokens and "frequency" in tokens and "waived" in tokens
            )
            if section_end or code_header or _is_coverage_footer_row(row):
                close_current()
                if section_end:
                    collecting = False
                continue
            if _row_waived_flag(row, waived_x0):
                close_current()
                name = _row_category_name(row, waived_x0)
                if not name or _PROCEDURE_CODE_ROW.match(name):
                    continue
                text = _frequency_column_text(row, frequency_x0, frequency_x1)
                current_name = name
                parts = [text] if text else []
                continue
            if current_name:
                extra = _frequency_column_text(row, frequency_x0, frequency_x1)
                if extra:
                    parts.append(extra)
    close_current()
    return found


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
            is_table_header = "waived" in tokens and (
                "category" in tokens or ("code" in tokens and "frequency" in tokens)
            )
            if is_table_header:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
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
            is_table_header = "waived" in tokens and (
                "category" in tokens or ("code" in tokens and "frequency" in tokens)
            )
            if is_table_header:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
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
    collecting = False
    waived_x0 = None
    age_x0 = None
    age_x1 = None
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and "waived" in tokens:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
                waived_x0 = float(anchor.get("x0", 0))
                ages = [word for word in row if _word_token(word) == "age"]
                waiting = next(
                    (word for word in row if _word_token(word) == "waiting"),
                    None,
                )
                if ages:
                    age_x0 = max(float(word.get("x0", 0)) for word in ages)
                if waiting is not None:
                    age_x1 = float(waiting.get("x0", 0))
                continue
            if not collecting or waived_x0 is None or age_x0 is None:
                continue
            if (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            ):
                return ""
            if not _row_waived_flag(row, waived_x0):
                continue
            name = _row_category_name(row, waived_x0)
            if name.lower() != target:
                continue
            right_edge = age_x1 if age_x1 is not None else age_x0 + 90
            amounts = [
                word
                for word in row
                if age_x0 - 2 <= float(word.get("x0", 0)) < right_edge - 2
            ]
            amounts.sort(key=lambda word: float(word.get("x0", 0)))
            if amounts:
                return _clean_extracted(
                    " ".join(str(word.get("text") or "").strip() for word in amounts)
                )
    return ""


def _frequency_limitation_for_category(page_word_lists, category):
    """Frequency Limitation text for one Coverage category, including wrapped lines."""
    target = str(category or "").strip().lower()
    if not target:
        return ""
    for name, text in _coverage_frequencies(page_word_lists):
        if name.lower() == target:
            return text
    return ""


def _plan_note_categories(page_word_lists):
    """Categories whose Frequency Limitation is exactly "Other - See plan notes"."""
    return [
        name
        for name, text in _coverage_frequencies(page_word_lists)
        if _SEE_PLAN_NOTES_RE.fullmatch(text)
    ]


def _plan_note_field_key(category, index, used):
    slug = re.sub(r"[^a-z0-9]+", "_", str(category or "").lower()).strip("_")
    slug = slug or "category"
    field = f"plan_note__{slug}"[:80]
    if field in used:
        field = f"plan_note__{index}_{slug}"[:80]
    used.add(field)
    return field


def plan_note_form_fields(page_word_lists):
    """One text field per category whose frequency says to see the plan notes.

    The categories come from the uploaded PDF, so a different file produces
    a different set of fields.
    """
    entries = []
    seen = set()
    used_fields = set()
    for index, name in enumerate(_plan_note_categories(page_word_lists)):
        key = name.lower()
        if key in seen:
            continue
        seen.add(key)
        target = _PLAN_NOTE_TARGETS.get(key)
        if target:
            field, label = target
            if field in used_fields:
                field = _plan_note_field_key(name, index, used_fields)
            else:
                used_fields.add(field)
        else:
            field = _plan_note_field_key(name, index, used_fields)
            label = name
        entries.append({"category": name, "field": field, "label": label})
    graft_frequency = _procedure_code_frequency(page_word_lists, "D7953")
    if graft_frequency is not None and not _limitation_text_for_form(graft_frequency):
        if "bone_graft_d7953_limitations" not in used_fields:
            entries.append(
                {
                    "category": "D7953 Bone Graft",
                    "field": "bone_graft_d7953_limitations",
                    "label": "D7953 Bone Graft Limitations",
                }
            )
    graft_coverage = _procedure_code_coverage(page_word_lists, "D7953")
    if graft_coverage is not None and not graft_coverage:
        if "bone_graft_d7953" not in used_fields:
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
    return values


def _waiting_period_entries(page_word_lists):
    """Category rows whose Waiting Period (Months) is greater than zero.

    Each match is "<Category> - <months> (Months)".
    """
    collecting = False
    waived_x0 = None
    waiting_x0 = None
    entries = []
    for words in page_word_lists or []:
        for row in _cluster_word_rows(words):
            tokens = {_word_token(word) for word in row}
            if "category" in tokens and "waived" in tokens:
                collecting = True
                ded = next((word for word in row if _word_token(word) == "ded"), None)
                anchor = ded or next(
                    word for word in row if _word_token(word) == "waived"
                )
                waived_x0 = float(anchor.get("x0", 0))
                waiting = next(
                    (word for word in row if _word_token(word) == "waiting"),
                    None,
                )
                if waiting is not None:
                    waiting_x0 = float(waiting.get("x0", 0))
                continue
            if not collecting or waived_x0 is None or waiting_x0 is None:
                continue
            if (
                "frequency" in tokens
                and "limitation" in tokens
                and "waived" not in tokens
            ):
                return ", ".join(entries)
            flags = [
                word
                for word in row
                if _word_token(word) in {"yes", "no"}
                and waived_x0 - 4 <= float(word.get("x0", 0)) <= waived_x0 + 30
            ]
            if not flags:
                continue
            category_words = [
                word
                for word in row
                if float(word.get("x0", 0)) < waived_x0 - 6
            ]
            category_words.sort(key=lambda word: float(word.get("x0", 0)))
            name = _clean_extracted(
                " ".join(str(word.get("text") or "").strip() for word in category_words)
            )
            if not name or _PROCEDURE_CODE_ROW.match(name):
                continue
            months = [
                word
                for word in row
                if float(word.get("x0", 0)) >= waiting_x0 - 8
                and re.fullmatch(r"\d+", str(word.get("text") or "").strip())
            ]
            if not months:
                continue
            months.sort(key=lambda word: float(word.get("x0", 0)))
            value = int(str(months[-1].get("text") or "").strip())
            if value <= 0:
                continue
            entries.append(f"{name} - {value} (Months)")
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
    if not found.get("group_number"):
        group_no = _group_no_from_words(words)
        if group_no:
            found["group_number"] = group_no
    carrier_values = _carrier_column_values(page_word_lists)
    if carrier_values.get("insurance_mailing_address"):
        found["insurance_mailing_address"] = carrier_values["insurance_mailing_address"]
    if carrier_values.get("carrier_phone"):
        found["carrier_phone"] = carrier_values["carrier_phone"]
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
        applies = _deductible_applies_categories(page_word_lists)
        if applies:
            found["deductible_applies_to"] = applies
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
        sealants_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Preventive: Sealant"
            )
        )
        if sealants_limit:
            found["sealants_limitations"] = sealants_limit
    if not found.get("age_limit_fluoride"):
        age_limit_fluoride = _age_limitation_max_for_category(
            page_word_lists, "Preventive: Fluoride"
        )
        if age_limit_fluoride:
            found["age_limit_fluoride"] = age_limit_fluoride
    if not found.get("age_limit_sealants"):
        age_limit_sealants = _age_limitation_max_for_category(
            page_word_lists, "Preventive: Sealant"
        )
        if age_limit_sealants:
            found["age_limit_sealants"] = age_limit_sealants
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
        perio_maint_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Periodontics: Perio Maintenance"
            )
        )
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
        arestin_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Periodontics: Arestin"
            )
        )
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
    graft_frequency = _procedure_code_frequency(page_word_lists, "D7953")
    if (
        graft_frequency
        and not found.get("bone_graft_d7953_limitations")
    ):
        graft_limit = _limitation_text_for_form(graft_frequency)
        if graft_limit:
            found["bone_graft_d7953_limitations"] = graft_limit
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
        nitrous_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Adjunct: Conscious Sedation"
            )
        )
        if nitrous_limit:
            found["nitrous_d9230_limitations"] = nitrous_limit
    if not found.get("nightguard_d9944_limitations"):
        nightguard_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Adjunct: Nightguards"
            )
        )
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
            found["ortho_age_limits"] = ortho_age_limits
    if not found.get("ortho_deductible"):
        ortho_deductible = _ortho_deductible_text(page_word_lists)
        if ortho_deductible:
            found["ortho_deductible"] = ortho_deductible
    if not found.get("fluoride_d1206_limitations"):
        fluoride_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Preventive: Fluoride"
            )
        )
        if fluoride_limit:
            found["fluoride_d1206_limitations"] = fluoride_limit
    if not found.get("limited_exams_limitations"):
        limited_limit = _limitation_text_for_form(
            _frequency_limitation_for_category(
                page_word_lists, "Diagnostic: Limited Exam"
            )
        )
        if limited_limit:
            found["limited_exams_limitations"] = limited_limit
    if not found.get("waiting_periods"):
        waiting_periods = _waiting_period_entries(page_word_lists)
        if waiting_periods:
            found["waiting_periods"] = waiting_periods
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
        elif extracted:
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


def _join_csv_parts(*parts):
    cleaned = [str(part or "").strip() for part in parts if str(part or "").strip()]
    return ", ".join(cleaned)


def build_output_pdf_bytes(values):
    """Build bordered Imagen form PDF (label + value / Percentage + Limitations)."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

    values = values or {}
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=letter,
        leftMargin=0.75 * inch,
        rightMargin=0.75 * inch,
        topMargin=0.75 * inch,
        bottomMargin=0.75 * inch,
    )

    header_bg = colors.HexColor("#60caf3")
    border = colors.HexColor("#333333")
    last_col = 2  # label | Percentage | Limitations
    cell_style = ParagraphStyle(
        "ImagenCell",
        fontName="Helvetica",
        fontSize=11,
        leading=14,
        textColor=colors.HexColor("#222222"),
    )
    header_style = ParagraphStyle(
        "ImagenHeader",
        fontName="Helvetica-Bold",
        fontSize=13,
        leading=16,
        alignment=1,  # center
        textColor=colors.white,
    )
    subheader_style = ParagraphStyle(
        "ImagenSubHeader",
        fontName="Helvetica-Bold",
        fontSize=11,
        leading=14,
        alignment=1,
        textColor=colors.white,
    )

    def cell(text):
        return Paragraph(str(text or "").replace("&", "&amp;").replace("<", "&lt;"), cell_style)

    def section_header(title):
        # 3 cells so Table stays consistent; SPAN covers all columns.
        return [Paragraph(title, header_style), "", ""]

    def label_value_row(label, value=""):
        # Value spans Percentage + Limitations columns for earlier sections.
        return [cell(label), cell(value), ""]

    patient_value = _join_csv_parts(
        values.get("patient_name"), values.get("patient_dob")
    )
    subscriber_value = _join_csv_parts(
        values.get("subscriber_name"), values.get("subscriber_dob")
    )
    subscriber_id = str(values.get("pms_subscriber_id") or "").strip()
    payer = str(values.get("pms_payer") or "").strip()
    insurance_company_phone = str(values.get("insurance_company_phone") or "").strip() or payer

    def v(key):
        text = str(values.get(key) or "").strip()
        if key in DATE_FIELD_KEYS:
            return _format_mmddyyyy(text)
        return text

    personal_rows = [
        section_header("Personal Information"),
        label_value_row("Patient name, DOB", patient_value),
        label_value_row("Subscriber Name, DOB", subscriber_value),
        label_value_row("Subscriber ID #", subscriber_id),
        label_value_row("Insurance Company/Phone #", insurance_company_phone),
        label_value_row("Insurance Mailing Address", v("insurance_mailing_address")),
        label_value_row("Payer ID #", v("payer_id")),
        label_value_row("Group Name", v("group_name")),
        label_value_row("Group Number", v("group_number")),
        label_value_row("Provider Network Status", v("provider_network_status")),
        label_value_row("Coordination of Benefits", v("coordination_of_benefits")),
    ]
    benefit_rows = [
        section_header("Benefit Breakdown"),
        label_value_row("Effective Date of Plan", v("effective_date_of_plan")),
        label_value_row("Calendar or Fiscal Year", v("calendar_or_fiscal_year")),
        label_value_row("Annual Max Amount", v("annual_max_amount")),
        label_value_row("Annual Max Remaining", v("annual_max_remaining")),
        label_value_row("Individual Deductible", v("individual_deductible")),
        label_value_row("Individual Deductible Met", v("individual_deductible_met")),
        label_value_row("Family Deductible", v("family_deductible")),
        label_value_row("Family Deductible Met", v("family_deductible_met")),
        label_value_row(
            "Deductible Applies to: Prev/Basic/Major/Ortho",
            v("deductible_applies_to"),
        ),
        label_value_row(
            "Preventative/Diagnostic Subject to Annual Max? Yes/No",
            v("preventative_subject_to_annual_max"),
        ),
    ]
    coverage_rows = [
        section_header("Coverage Percentage & Limitations"),
        label_value_row("Preventative", v("preventative")),
        label_value_row("Basic", v("basic")),
        label_value_row("Major", v("major")),
        label_value_row("Endo", v("endo")),
        label_value_row("Perio", v("perio")),
        label_value_row("Oral Surgery", v("oral_surgery")),
        label_value_row(
            "Missing Tooth Clause? Y/N Notes", v("missing_tooth_clause")
        ),
        label_value_row(
            "Waiting Periods? Y/N – Which procedures?",
            v("waiting_periods"),
        ),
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
            cell(v("periodic_exams")),
            cell(v("periodic_exams_limitations")),
        ],
        [
            cell("Limited Exams (D0140):"),
            cell(v("limited_exams")),
            cell(v("limited_exams_limitations")),
        ],
        [
            cell("FMX/Pano Frequency (D0210/D0330)"),
            cell(v("fmx_pano_frequency")),
            cell(v("fmx_pano_frequency_limitations")),
        ],
        # Merged Percentage + Limitations into one value cell
        [cell("FMX/Pano Shared freq? Yes/No"), cell(v("fmx_pano_shared_freq")), ""],
        [cell("D0220: PAs"), cell(v("pas_d0220")), cell(v("pas_d0220_limitations"))],
        [
            cell("Bitewings (D0274)"),
            cell(v("bitewings_d0274")),
            cell(v("bitewings_d0274_limitations")),
        ],
        [
            cell("Prophy (D1120 or D1110)"),
            cell(v("prophy_coverage")),
            cell(v("prophy_limitations")),
        ],
        [
            cell("Fluoride (D1206)"),
            cell(v("fluoride_d1206")),
            cell(v("fluoride_d1206_limitations")),
        ],
        # Merged Percentage + Limitations into one value cell
        [cell("Age Limit on Fluoride?"), cell(v("age_limit_fluoride")), ""],
        [
            cell("Sealants (D1351)"),
            cell(v("sealants_d1351")),
            cell(v("sealants_limitations")),
        ],
        # Merged Percentage + Limitations into one value cell
        [cell("Age Limit on Sealants"), cell(v("age_limit_sealants")), ""],
        [cell("Perm Molars only?"), cell(v("perm_molars_only")), ""],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("D2391 Posterior Composite"),
            cell(v("posterior_composite_d2391")),
            cell(v("posterior_composite_d2391_limitations")),
        ],
        # Merged Percentage + Limitations into one value cell
        [
            cell("Downgrades on Posterior Composites? Yes/No"),
            cell(v("downgrades_posterior_composites")),
            "",
        ],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [cell("D2740 Posterior Crown:"), cell(v("crown_d2740")), cell(v("crown_d2740_limitations"))],
        # Merged Percentage + Limitations into one value cell
        [cell("Crowns Downgrade:"), cell(v("crowns_downgrade")), ""],
        [cell("D2950 Build Up"), cell(v("buildup_d2950")), cell(v("buildup_d2950_limitations"))],
        # Merged Percentage + Limitations into one value cell
        [cell("Paid at Prep or Seat Date?"), cell(v("paid_at_prep_or_seat")), ""],
        [cell("Endo D3310"), cell(v("endo_d3310")), cell(v("endo_d3310_limitations"))],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("Perio Maintenance (D4910)"),
            cell(v("perio_maint")),
            cell(v("perio_maint_limitations")),
        ],
        # Merged Percentage + Limitations into one value cell
        [
            cell("Frequency of D4910 combined with D1110?"),
            cell(v("frequency_d4910_d1110")),
            "",
        ],
        [
            cell("Scaling & Root Planning (D4341/D4342)"),
            cell(v("srp_d4341")),
            cell(v("srp_d4341_limitations")),
        ],
        # Merged Percentage + Limitations into one value cell
        [
            cell("How many quads allowed in one day?"),
            cell(v("quads_allowed_one_day")),
            "",
        ],
        [cell("D4381 Arestin"), cell(v("arestin_d4381")), cell(v("arestin_d4381_limitations"))],
        [cell("D4355 FMD"), cell(v("fmd_d4355")), cell(v("fmd_d4355_limitations"))],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("D5110 Denture"),
            cell(v("denture_d5110")),
            cell(v("denture_d5110_limitations")),
        ],
        # Empty row spanning label + Percentage + Limitations
        ["", "", ""],
        [
            cell("D6010 Implant"),
            cell(v("implant_d6010")),
            cell(v("implant_d6010_limitations")),
        ],
        [
            cell("D6057 Abutment"),
            cell(v("abutment_d6057")),
            cell(v("abutment_d6057_limitations")),
        ],
        [
            cell("D6058 Implant Crown"),
            cell(v("implant_crown_d6058")),
            cell(v("implant_crown_d6058_limitations")),
        ],
        [
            cell("D7140 Simple Extraction"),
            cell(v("simple_extraction_d7140")),
            cell(v("simple_extraction_d7140_limitations")),
        ],
        [
            cell("D7210 Surgical Extraction"),
            cell(v("surgical_extraction_d7210")),
            cell(v("surgical_extraction_d7210_limitations")),
        ],
        [
            cell("D7953 Bone Graft"),
            cell(v("bone_graft_d7953")),
            cell(v("bone_graft_d7953_limitations")),
        ],
        [
            cell("D9110 Palliative"),
            cell(v("palliative_d9110")),
            cell(v("palliative_d9110_limitations")),
        ],
        [
            cell("D9223 Sedation"),
            cell(v("sedation_d9223")),
            cell(v("sedation_d9223_limitations")),
        ],
        [
            cell("D9230 Nitrous"),
            cell(v("nitrous_d9230")),
            cell(v("nitrous_d9230_limitations")),
        ],
        [
            cell("D9944 Occlusal Guard/Limitation"),
            cell(v("nightguard_d9944")),
            cell(v("nightguard_d9944_limitations")),
        ],
    ]
    orthodontics_rows = [
        section_header("Orthodontics"),
        [cell("Orthodontics"), cell(v("orthodontics_coverage")), cell(v("orthodontics_notes"))],
        [cell("Age Limits"), cell(v("ortho_age_limits")), ""],
        [cell("Ortho Lifetime Max"), cell(v("ortho_lifetime_max")), ""],
        [cell("Ortho LTM Remaining"), cell(v("ortho_ltm_remaining")), ""],
        [cell("Ortho Deductible"), cell(v("ortho_deductible")), ""],
        # Common History header directly below Ortho Deductible
        [Paragraph("History", header_style), "", ""],
        [cell("Exam"), cell(v("exam")), ""],
        [cell("Prophy"), cell(v("prophy")), ""],
        [cell("Bitewings"), cell(v("bitewings")), ""],
        [cell("Fluoride"), cell(v("fluoride")), ""],
        [cell("Pano/ FMX"), cell(v("pano_fmx")), ""],
        # Empty bar: club columns with header background
        ["", "", ""],
        [cell("Verified By"), cell(v("verified_by")), ""],
        [cell("Date Verified"), cell(v("date_verified")), ""],
    ]
    for note in values.get("_extra_plan_notes") or []:
        category = str(note.get("category") or "").strip()
        note_text = str(note.get("value") or "").strip()
        if category and note_text:
            frequencies_rows.append([cell(category), cell(""), cell(note_text)])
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
        orthodontics_start,
    ]
    frequencies_subheader_row = frequencies_start + 1
    # Ortho Deductible is offset 5; History header is the next row.
    orthodontics_history_header_row = orthodontics_start + 6
    # Within frequencies_rows: merged value cells (Percentage + Limitations)
    frequencies_merged_value_rows = [
        frequencies_start + 5,  # FMX/Pano Shared freq? Yes/No
        frequencies_start + 10,  # Age Limit on Fluoride?
        frequencies_start + 12,  # Age Limit on Sealants
        frequencies_start + 13,  # Perm Molars only?
        frequencies_start + 16,  # Downgrades on Posterior Composites?
        frequencies_start + 19,  # Crowns Downgrade:
        frequencies_start + 21,  # Paid at Prep or Seat Date?
        frequencies_start + 25,  # Frequency of D4910 combined with D1110?
        frequencies_start + 27,  # How many quads allowed in one day?
    ]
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
    # Earlier sections + selected Frequencies rows: value spans Percentage + Limitations.
    value_span_rows = [
        idx
        for idx in range(frequencies_start)
        if idx not in section_header_rows
    ] + frequencies_merged_value_rows + history_value_span_rows
    # Empty colored bar after Pano/FMX (club all columns, header background).
    orthodontics_empty_bar_row = orthodontics_start + len(orthodontics_rows) - 3

    col_widths = [3.0 * inch, 2.0 * inch, 2.0 * inch]
    table = Table(table_data, colWidths=col_widths, hAlign="LEFT")
    style_commands = [
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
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
        .date-field.field-invalid { border-color: #d32f2f; }
        .field-error {
            margin: 6px 0 0;
            color: #b71c1c;
            font-size: 0.85em;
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
        #plan-note-fields {
            grid-column: 1 / -1;
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 14px 28px;
            margin-top: 8px;
            padding: 4px 16px 16px;
            border: 1px solid #e8eaf6;
            border-radius: 10px;
            background: #fafbff;
        }
        #plan-note-fields:empty { display: none; }
        #plan-note-fields .form-section-title {
            border-top: none;
            margin-top: 0;
            padding-top: 12px;
        }
        #plan-note-fields .section-note {
            grid-column: 1 / -1;
            margin: 4px 0 2px;
            color: #666;
            font-size: 0.92em;
        }
        .actions { display: flex; gap: 10px; flex-wrap: wrap; margin-top: 8px; }
        @media (max-width: 980px) {
            .form-grid, #plan-note-fields { grid-template-columns: 1fr; }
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
        .status {
            margin: 16px 0;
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
    {% if key in date_fields %}
    <div class="date-field">
        <input type="text" id="{{ key }}" name="{{ key }}" placeholder="MM/DD/YYYY" maxlength="10" inputmode="numeric" value="{{ values.get(key, '') }}" autocomplete="off">
        <input type="date" id="{{ key }}_picker" aria-label="Choose date" value="{{ date_input_value(values.get(key, '')) }}">
    </div>
    {% else %}
    <input type="text" id="{{ key }}" name="{{ key }}" placeholder="{{ placeholders.get(key, '') }}" value="{{ values.get(key, '') }}">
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
            <p class="hint">Values from the allocation Link fill in automatically. Upload a PDF to add a text field for each Frequency Limitation that says “Other - See plan notes.” Preview fills the other matching fields and opens the PDF.</p>
            <div id="status" class="status"></div>
            <form id="imagen-row-form">
                {% for key, label in pdf_only_fields %}
                <input type="hidden" id="{{ key }}" name="{{ key }}" value="{{ values.get(key, '') }}">
                {% endfor %}
                <div class="form-grid">
                    <h3 class="form-section-title">Required from Link</h3>
                    {% for key, label in fields %}
                    <div class="form-group">
                        <label for="{{ key }}">{{ label }}</label>
                        {{ field_input(key) }}
                    </div>
                    {% endfor %}
                    {% for section_title, section_fields in optional_sections %}
                    <h3 class="form-section-title">{{ section_title }}</h3>
                    {% for key, label in section_fields %}
                    <div class="form-group">
                        <label for="{{ key }}">{{ label }}</label>
                        {{ field_input(key) }}
                    </div>
                    {% endfor %}
                    {% endfor %}
                    <input type="hidden" id="plan_note_manifest" name="plan_note_manifest" value="[]">
                    <div class="form-footer">
                        <div class="upload-box">
                            <div class="form-group" style="margin-bottom: 0;">
                                <label for="pdf">Upload PDF</label>
                                <input type="file" id="pdf" name="pdf" accept="application/pdf,.pdf">
                            </div>
                        </div>
                    </div>
                    <div id="plan-note-fields"></div>
                    <div class="form-footer">
                        <div class="actions">
                            <button type="button" class="secondary" id="preview-btn">Preview</button>
                            <button type="submit" id="process-btn" disabled>Process</button>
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

        function setPreviewLoading(active, message) {
            if (message && previewLoaderText) previewLoaderText.textContent = message;
            if (!previewLoader) return;
            previewLoader.classList.toggle('open', active);
            previewLoader.setAttribute('aria-hidden', active ? 'false' : 'true');
            const button = document.getElementById('preview-btn');
            if (button) button.disabled = active;
        }

        function textFieldsAreFilled() {
            const fields = form.querySelectorAll('input[type="text"]');
            if (!fields.length) return false;
            return Array.prototype.every.call(fields, function (input) {
                return String(input.value || '').trim() !== '';
            });
        }

        function updateProcessButton() {
            const button = document.getElementById('process-btn');
            if (button) button.disabled = !textFieldsAreFilled();
            if (fieldValidationOn) showFieldValidation();
        }

        let fieldValidationOn = false;

        function showFieldValidation() {
            let firstInvalid = null;
            form.querySelectorAll('input[type="text"]').forEach(function (input) {
                const empty = String(input.value || '').trim() === '';
                const group = input.closest('.form-group');
                const dateWrap = input.closest('.date-field');
                input.classList.toggle('field-invalid', empty && !dateWrap);
                if (dateWrap) dateWrap.classList.toggle('field-invalid', empty);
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
                message.textContent = 'Please fill this field.';
                if (!firstInvalid) firstInvalid = group;
            });
            return firstInvalid;
        }

        function clearFieldValidation() {
            fieldValidationOn = false;
            form.querySelectorAll('.field-error').forEach(function (message) {
                message.remove();
            });
            form.querySelectorAll('.field-invalid').forEach(function (input) {
                input.classList.remove('field-invalid');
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
                    updateProcessButton();
                    return;
                }
                textInput.value = toUsDate(iso);
                picker.value = iso;
                updateProcessButton();
            }
            textInput.addEventListener('change', commitTextDate);
            textInput.addEventListener('blur', commitTextDate);
            picker.addEventListener('change', function () {
                if (!picker.value || !isRealIsoDate(picker.value)) {
                    textInput.value = '';
                    picker.value = '';
                    updateProcessButton();
                    return;
                }
                textInput.value = toUsDate(picker.value);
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
                Object.keys(values).forEach(function (key) {
                    const input = document.getElementById(key);
                    if (!input) return;
                    const next = values[key] || '';
                    if (input.type === 'date') return;
                    input.value = next;
                    const picker = document.getElementById(key + '_picker');
                    if (picker) picker.value = toIsoDate(next);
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
                previewFrame.src = previewObjectUrl;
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
            const host = document.getElementById('plan-note-fields');
            const manifest = document.getElementById('plan_note_manifest');
            const kept = {};
            host.querySelectorAll('input[type="text"]').forEach(function (input) {
                kept[input.name] = input.value;
            });
            host.innerHTML = '';
            const list = Array.isArray(notes) ? notes : [];
            if (!list.length) {
                manifest.value = '[]';
                updateProcessButton();
                return;
            }
            const title = document.createElement('h3');
            title.className = 'form-section-title';
            title.textContent = 'Plan notes';
            host.appendChild(title);
            const note = document.createElement('p');
            note.className = 'section-note';
            note.textContent = 'These Frequency Limitation values say Other - See plan notes. Type the note for each one.';
            host.appendChild(note);
            list.forEach(function (note) {
                const hidden = document.getElementById(note.field);
                if (hidden && hidden.type === 'hidden') hidden.remove();
                const group = document.createElement('div');
                group.className = 'form-group';
                const label = document.createElement('label');
                label.htmlFor = note.field;
                label.textContent = note.label;
                const input = document.createElement('input');
                input.type = 'text';
                input.id = note.field;
                input.name = note.field;
                input.placeholder = 'Enter plan notes';
                input.value = kept[note.field] || '';
                group.appendChild(label);
                group.appendChild(input);
                host.appendChild(group);
            });
            manifest.value = JSON.stringify(list);
            updateProcessButton();
        }

        form.addEventListener('input', function (event) {
            if (event.target && event.target.matches && event.target.matches('input[type="text"]')) {
                updateProcessButton();
            }
        });
        form.addEventListener('change', function (event) {
            if (event.target && event.target.matches && event.target.matches('input[type="text"]')) {
                updateProcessButton();
            }
        });

        form.addEventListener('submit', async function (event) {
            event.preventDefault();
            if (!textFieldsAreFilled()) {
                updateProcessButton();
                return;
            }
            const filled = await fillFromUploadedPdf();
            if (!filled.ok) return;
            if (!textFieldsAreFilled()) {
                fieldValidationOn = true;
                updateProcessButton();
                const firstInvalid = showFieldValidation();
                if (firstInvalid) {
                    firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                }
                showStatus('Fill every text field before processing.', 'error');
                return;
            }
            showStatus('Creating PDF…', 'info');
            try {
                const blob = await requestPdf('/imagen-row/process');
                const url = URL.createObjectURL(blob);
                const link = document.createElement('a');
                link.href = url;
                link.download = 'imagen-row.pdf';
                document.body.appendChild(link);
                link.click();
                link.remove();
                URL.revokeObjectURL(url);
                showStatus('PDF downloaded.', 'success');
            } catch (err) {
                showStatus(err.message || 'Process failed.', 'error');
            }
        });

        updateProcessButton();
    </script>
</body>
</html>
"""


def render_page(values, error=""):
    from flask import render_template_string

    return render_template_string(
        PAGE_TEMPLATE,
        fields=FORM_FIELDS,
        optional_sections=OPTIONAL_FIELD_SECTIONS,
        pdf_only_fields=PDF_ONLY_FIELDS,
        date_fields=DATE_FIELD_KEYS,
        placeholders={},
        date_input_value=_to_date_input_value,
        values=values or {},
        error=error or "",
    )
