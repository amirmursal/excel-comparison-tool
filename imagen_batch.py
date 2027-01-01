"""Imagen batch: one carrier, one allocation Excel, one folder of PDFs.

The same reading and output as the Imagen Row Form, for many patients at once.
There is no screen here; the desktop app and the command line both use this file.

    python imagen_batch.py --carrier metlife --excel "MetLife allocation.xlsx" \
        --pdfs PDFs --out Exports --verified-by "Jane Doe"

Rules (R1-R12): specs/2026-12-26-desktop-batch-app/requirements.md.
Nothing here writes patient details to a log.
"""

import argparse
import logging
import multiprocessing
import os
import re
import sys
import unicodedata
from concurrent.futures import ProcessPoolExecutor, as_completed
from concurrent.futures.process import BrokenProcessPool
from dataclasses import dataclass, field
from datetime import date
from typing import Dict, List, Optional
from urllib.parse import parse_qs, urlsplit

import imagen_row_form as form
from imagen_plan_build import plan_build_text

DEFAULT_WORKERS = 4

# Before reading
MATCHED = "Matched"
MISSING_PDF = "Missing PDF"
NEEDS_CHOICE = "Needs a choice"
BAD_LINK = "Link problem"
# After reading
READY = "Ready"
NEEDS_FIELDS = "Needs fields"
FAILED = "Failed"


class BatchError(Exception):
    """A problem with the whole batch, worded for the user."""


@dataclass
class BatchRow:
    """One patient of the batch."""

    row_id: int
    where: str
    link_values: Dict[str, str] = field(default_factory=dict)
    status: str = ""
    message: str = ""
    pdf_path: str = ""
    candidates: List[str] = field(default_factory=list)
    values: Dict[str, object] = field(default_factory=dict)
    plan_notes: List[dict] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    missing_bv: List[str] = field(default_factory=list)
    missing_ev: List[str] = field(default_factory=list)
    exported: List[str] = field(default_factory=list)

    @property
    def patient(self):
        return self.link_values.get("patient_name", "")

    @property
    def missing(self):
        """Empty required fields; one that BV and EV both need counts once."""
        return list(dict.fromkeys(self.missing_ev + self.missing_bv))

    @property
    def incomplete(self):
        return bool(self.missing)


# --- Carriers -------------------------------------------------------------


def carrier_choices(page=None):
    """Carriers of one form (form.IMAGEN_PAGE or form.NH_PAGE), or of both."""
    return page.choices if page else form.IMAGEN_PAGE.choices + form.NH_PAGE.choices


def carrier_name(source):
    """Name used in the export folder."""
    if source == form.PDF_SOURCE_DENTICON:
        return "Denticon"
    return form.PDF_SOURCE_PAYERS.get(source) or dict(carrier_choices())[source]


def network_label(source, network):
    """Checked Provider Network Status. Guardian and Principal must have it
    before reading. For the others it is optional: it fills the field when the
    PDF does not print it."""
    if source not in dict(carrier_choices()):
        raise BatchError("Choose a carrier.")
    choice = form.network_choice(network)
    if not choice and str(network or "").strip():
        raise BatchError("Provider Network Status must be In or Out.")
    if not choice and not form.mapped_source_needs_network(source):
        return ""
    if not choice:
        raise BatchError(
            f"{carrier_name(source)} needs Provider Network Status (In or Out) "
            "before the PDFs are read."
        )
    return form.NETWORK_STATUS_LABELS[choice]


# --- Allocation Excel -----------------------------------------------------


def _cell_link(cell):
    """URL of a Link cell: its hyperlink, a HYPERLINK formula, or its text."""
    if cell.hyperlink is not None and cell.hyperlink.target:
        return str(cell.hyperlink.target).strip()
    text = str(cell.value or "").strip()
    formula = re.match(r'=\s*HYPERLINK\(\s*"([^"]+)"', text, re.IGNORECASE)
    return formula.group(1) if formula else text


def values_from_link(url):
    """Form values of an allocation link. The link is only read, never opened.

    The payer is left out: the carrier of the batch decides it (R2, R3).
    """
    query = parse_qs(urlsplit(str(url or "").strip()).query)
    values = form.values_from_query({key: items[0] for key, items in query.items()})
    values["pms_payer"] = ""
    return values


def _link_header(sheet):
    """(row number, link column, patient column) of the header, or None."""
    for cells in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 10)):
        names = {}
        for cell in cells:
            names.setdefault(str(cell.value or "").strip().lower(), cell.column)
        if "link" in names:
            return cells[0].row, names["link"], names.get("patient name")
    return None


def read_allocation(path):
    """BatchRows of every sheet with a Link column.

    An allocation file can repeat a patient in an agent sheet and in a combined
    sheet, so the same link counts once.
    """
    from openpyxl import load_workbook

    if not str(path).lower().endswith((".xlsx", ".xlsm")):
        raise BatchError("Choose an .xlsx Excel file.")
    try:
        workbook = load_workbook(path)
    except PermissionError:
        raise BatchError("The Excel file cannot be opened. Close it in Excel and try again.")
    except Exception:
        raise BatchError("The Excel file cannot be read.")
    rows, seen, has_link_column = [], set(), False
    for sheet in workbook.worksheets:
        header = _link_header(sheet)
        if not header:
            continue
        has_link_column = True
        header_row, link_column, patient_column = header
        for number in range(header_row + 1, sheet.max_row + 1):
            url = _cell_link(sheet.cell(number, link_column))
            if not url and all(cell.value in (None, "") for cell in sheet[number]):
                continue
            if url and url in seen:
                continue
            seen.add(url)
            row = BatchRow(len(rows) + 1, f"{sheet.title}, row {number}")
            try:
                row.link_values = values_from_link(url)
            except ValueError:
                row.link_values = {}
            if not row.patient:
                row.status = BAD_LINK
                row.message = (
                    "The link has no patient name." if url else "The Link cell is empty."
                )
                if patient_column:
                    shown = str(sheet.cell(number, patient_column).value or "").strip()
                    row.link_values = {**row.link_values, "patient_name": shown}
            rows.append(row)
    if not has_link_column:
        raise BatchError("No Link column was found in this Excel file.")
    if not rows:
        raise BatchError("The Link column has no patients.")
    return rows


# --- Matching PDFs to patients ---------------------------------------------


def _name_key(text):
    # A Mac writes accents in file names as separate characters.
    return form._pdf_name_part(unicodedata.normalize("NFC", str(text or "")))


def _file_fit(stem, patient, payers):
    """"sure", "maybe" or "" for a PDF name and a patient name.

    "Doe, Jo" fits "Doe, Jo" and "Doe, Jo - anything". "Doe, Jo Ann" can be
    another person, so it is only "maybe" (unless the extra word is the carrier).
    """
    if not patient or not stem.startswith(patient):
        return ""
    rest = stem[len(patient):]
    if not rest:
        return "sure"
    if rest[0] not in " -":
        return ""
    if re.match(r"\s+-|-\s", rest) or rest.strip(" -") in payers:
        return "sure"
    return "maybe"


def list_pdfs(folder):
    try:
        names = os.listdir(folder)
    except OSError:
        raise BatchError("The PDF folder cannot be opened.")
    return sorted(
        name for name in names
        if name.lower().endswith(".pdf")
        and not name.startswith((".", "~"))
        and os.path.isfile(os.path.join(folder, name))
    )


def match_pdfs(rows, folder, source):
    """Set the PDF of each row. Returns the PDF names that belong to nobody."""
    payers = {
        _name_key(name)
        for name in (carrier_name(source), dict(carrier_choices())[source])
    }
    open_rows = [row for row in rows if row.status != BAD_LINK]
    by_name = {}
    for row in open_rows:
        by_name.setdefault(_name_key(row.patient), []).append(row)
        row.pdf_path, row.candidates, row.message = "", [], ""
    sure, maybe, unused = {}, {}, []
    for name in list_pdfs(folder):
        stem = _name_key(name[:-4])
        fits = {key: _file_fit(stem, key, payers) for key in by_name}
        fits = {key: fit for key, fit in fits.items() if fit}
        if not fits:
            unused.append(name)
            continue
        longest = max(fits, key=len)  # "Doe, Jo Ann" wins from "Doe, Jo"
        target = sure if fits[longest] == "sure" else maybe
        target.setdefault(longest, []).append(name)
    for key, same_name in by_name.items():
        files = sure.get(key, []) + maybe.get(key, [])
        for row in same_name:
            if not files:
                row.status, row.message = MISSING_PDF, "No PDF with this patient name."
            elif len(same_name) == 1 and len(files) == 1 and key in sure:
                row.status = MATCHED
                row.pdf_path = os.path.join(folder, files[0])
            else:
                row.status = NEEDS_CHOICE
                row.candidates = [os.path.join(folder, name) for name in files]
                if len(same_name) > 1:
                    row.message = "More than one patient has this name."
                elif len(files) > 1:
                    row.message = "More than one PDF has this patient name."
                else:
                    row.message = "The PDF name has more words than the patient name."
    return unused


def choose_pdf(row, path):
    """The user's own choice of a PDF for one patient."""
    if row.status == BAD_LINK:
        raise BatchError("This row has no usable link.")
    if not os.path.isfile(path):
        raise BatchError("This PDF does not exist.")
    row.pdf_path, row.status, row.message = path, MATCHED, ""


# --- Reading ----------------------------------------------------------------


def _patient_name_warning(source, patient, text):
    """Warning when the patient's name is not printed in the PDF (R12)."""
    if source == form.PDF_SOURCE_DENTICON:
        return "Denticon PDFs print no patient name, so it could not be checked."
    letters = re.sub(r"[\W_]+", " ", unicodedata.normalize("NFC", str(text or ""))).casefold()
    if len(letters) < 100:
        return "The patient name could not be checked: this PDF has little readable text."
    printed = set(letters.split())
    words = [
        word
        for word in re.sub(r"[\W_]+", " ", unicodedata.normalize("NFC", patient)).casefold().split()
        if len(word) > 1
    ]
    if words and all(word in printed for word in words):
        return ""
    return "The patient name was not found in this PDF. Check that it is the right one."


def read_patient_pdf(path, source, link_values, network=""):
    """Read one PDF into form values, like an upload on the Imagen Row Form.

    Runs in its own process. A failure is returned, not raised, so one bad PDF
    does not stop the batch.
    """
    try:
        values = dict(link_values)
        # Denticon prints its own payer; the others use the carrier's name.
        values["pms_payer"] = form.PDF_SOURCE_PAYERS.get(source, "")
        needs_network = form.mapped_source_needs_network(source)
        if needs_network:
            values["provider_network_status"] = network
        patient = {"name": values.get("patient_name"), "dob": values.get("patient_dob")}
        with open(path, "rb") as handle:
            pdf_bytes = handle.read()
        reader = form.pdf_reader_for_source(
            source, form.network_choice(network) if needs_network else "", patient
        )
        text, extracted = reader(pdf_bytes)
        if not str(text or "").strip() and not extracted:
            return {"error": "No text was found in this PDF."}
        plan_notes = extracted.pop("_plan_notes", [])
        notice = extracted.pop("_patient_notice", "")
        filled, _updates = form.fill_missing_fields(values, extracted)
        typed_network = bool(network) and (
            needs_network or not filled["provider_network_status"]
        )
        if typed_network:
            filled["provider_network_status"] = network
        warnings = [notice, _patient_name_warning(source, values["patient_name"], text)]
        return {
            "values": filled,
            "typed_network": typed_network,
            "plan_notes": plan_notes,
            "warnings": [warning for warning in warnings if warning],
        }
    except FileNotFoundError:
        return {"error": "This PDF was moved or deleted."}
    except MemoryError:
        return {"error": "The computer ran out of memory reading this PDF."}
    except Exception as error:
        # The type only: an error text could repeat something from the PDF.
        return {"error": f"This PDF could not be read ({type(error).__name__})."}


def _start_worker():
    # One processor per PDF. Otherwise each OCR takes them all and they get in
    # each other's way.
    os.environ["OMP_THREAD_LIMIT"] = "1"
    # Harmless warnings about fonts and colors, hundreds per PDF.
    logging.getLogger("pdfminer").setLevel(logging.ERROR)


def _pool(workers):
    return ProcessPoolExecutor(
        max_workers=workers,
        mp_context=multiprocessing.get_context("spawn"),  # the only way on Windows
        initializer=_start_worker,
    )


def default_workers():
    """About 4, and always one processor free for the user."""
    return max(1, min(DEFAULT_WORKERS, (os.cpu_count() or 2) - 1))


def verifier_names(text):
    """"Ann, Bob" -> ["Ann", "Bob"]; an empty or repeated name counts once."""
    names = {}
    for part in str(text or "").split(","):
        name = " ".join(part.split())
        if name:
            names.setdefault(name.casefold(), name)
    return list(names.values())


def share_verifiers(text, rows):
    """verifier(row) that shares the patients of rows equally between the names
    in text: the name with the fewest patients so far is next. A patient who is
    read again keeps the name."""
    names = verifier_names(text)

    def verifier(row):
        kept = str(row.values.get("verified_by") or "").strip()
        if kept or not names:
            return kept
        given = [str(other.values.get("verified_by") or "").strip().casefold() for other in rows]
        return min(names, key=lambda name: given.count(name.casefold()))

    return verifier


def read_batch(
    rows, source, network="", verified_by="", date_verified="",
    workers=None, on_progress=None, cancelled=None,
):
    """Read the PDF of every Matched row. Failed rows can be read again.

    verified_by is the name, several names with commas between them, or the
    result of share_verifiers when rows is only a part of the batch.

    on_progress(row, done, total) runs after each PDF. cancelled() is asked
    after each PDF; the ones not started yet then stay Matched.
    """
    network = network_label(source, network)
    todo = [row for row in rows if row.pdf_path and row.status in (MATCHED, FAILED)]
    done = 0
    if not callable(verified_by):
        verified_by = share_verifiers(verified_by, rows)

    def finish(row, result):
        nonlocal done
        _apply_result(row, source, result, verified_by, date_verified)
        done += 1
        if on_progress:
            on_progress(row, done, len(todo))

    def stop():
        return bool(cancelled and cancelled())

    def job(row):
        return read_patient_pdf, row.pdf_path, source, row.link_values, network

    unfinished = list(todo)
    if unfinished and not stop():
        with _pool(min(workers or default_workers(), len(unfinished))) as pool:
            jobs = {}
            try:
                for row in todo:
                    jobs[pool.submit(*job(row))] = row
                for future in as_completed(jobs):
                    if future.cancelled():
                        continue
                    result = future.result()
                    unfinished.remove(jobs[future])
                    finish(jobs[future], result)
                    if stop():
                        for other in jobs:
                            other.cancel()
            except BrokenProcessPool:
                pass  # One PDF crashed its process; find out which one below.
    # Only after a crash: one by one, so only the bad PDF fails.
    for row in unfinished:
        if stop():
            break
        with _pool(1) as pool:
            try:
                result = pool.submit(*job(row)).result()
            except BrokenProcessPool:
                result = {"error": "This PDF stopped the reader."}
        finish(row, result)
    return rows


def _apply_result(row, source, result, verified_by, date_verified):
    if not callable(verified_by):
        verified_by = share_verifiers(verified_by, [row])
    row.missing_bv, row.missing_ev, row.exported = [], [], []
    if result.get("error"):
        row.status, row.message = FAILED, result["error"]
        row.values, row.plan_notes, row.warnings = {}, [], []
        return
    row.plan_notes, row.warnings, row.message = result["plan_notes"], result["warnings"], ""
    values = dict(result["values"])
    values["verified_by"] = verified_by(row)
    values["date_verified"] = form._format_mmddyyyy(
        date_verified or date.today().strftime("%m/%d/%Y")
    )
    # The form prints typed values bold; the network status was typed.
    values["_manual_fields"] = (
        ["provider_network_status"] if result["typed_network"] else []
    )
    values["_extra_plan_notes"] = []
    row.values = values
    check_row(row, source)


def missing_bv_fields(values, plan_notes, source):
    """Empty fields that keep Process BV disabled on the form: every visible
    field (Plan ID only where the carrier prints it) and every plan note."""
    skip = set()
    if "plan_id" not in form.ev_required_field_keys(source):
        skip.add("plan_id")
    fields = list(form.FORM_FIELDS + form.OPTIONAL_FORM_FIELDS)
    known = {key for key, _label in fields}
    fields += [
        (note["field"], note["label"]) for note in plan_notes if note["field"] not in known
    ]
    return [
        label for key, label in fields
        if key not in skip and not str(values.get(key) or "").strip()
    ]


def check_row(row, source):
    """Ready when both BV and EV are complete (R10)."""
    row.missing_bv = missing_bv_fields(row.values, row.plan_notes, source)
    row.missing_ev = form.missing_ev_fields(row.values, source)
    row.status = NEEDS_FIELDS if row.missing_bv or row.missing_ev else READY


def save_values(row, source, values):
    """Keep the values of the form after the user changed them. A changed
    patient has to be exported again."""
    if values != row.values:
        row.exported = []
    row.values = values
    check_row(row, source)


def fill_by_hand(row, source, verified_by="", date_verified=""):
    """Start an empty form for a PDF that cannot be read."""
    if row.status != FAILED:
        raise BatchError("Only a PDF that could not be read is filled in by hand.")
    values = dict(row.link_values, pms_payer=form.PDF_SOURCE_PAYERS.get(source, ""))
    filled, _updates = form.fill_missing_fields(values, {})
    result = {"values": filled, "plan_notes": [], "warnings": [], "typed_network": False}
    _apply_result(row, source, result, verified_by, date_verified)


# --- Export -----------------------------------------------------------------


def _numbered(path, number):
    stem, extension = os.path.splitext(path)
    return path if number == 1 else f"{stem} ({number}){extension}"


def export_folder(source, out_folder, today=None):
    day = (today or date.today()).isoformat()
    return os.path.join(out_folder, f"{day} - {form._download_name_part(carrier_name(source))}")


def export_row(row, source, out_folder, today=None, incomplete=False):
    """Save BV, EV and the plan build text of one Ready patient; with incomplete
    also of one who Needs fields, with those left blank. An existing file is
    never replaced; the three files get the same "(2)"."""
    if row.status != READY and not (incomplete and row.status == NEEDS_FIELDS):
        raise BatchError("Only patients who are ready can be exported.")
    folder = export_folder(source, out_folder, today)
    files = [
        (
            os.path.join(folder, form.output_pdf_download_name(row.values, variant, source)),
            form.build_output_pdf_bytes(row.values, variant=variant, source=source),
        )
        for variant in ("bv", "ev")
    ]
    bv_name = form.output_pdf_download_name(row.values, "bv", source)
    files.append((
        os.path.join(folder, re.sub(r"(-BV)?\.pdf$", "", bv_name) + "-Plan Build.txt"),
        plan_build_text(row.values).encode("utf-8"),
    ))
    os.makedirs(folder, exist_ok=True)
    number = 1
    while any(os.path.exists(_numbered(path, number)) for path, _data in files):
        number += 1
    written = []
    try:
        for path, data in files:
            path = _numbered(path, number)
            with open(path, "xb") as handle:  # "x" refuses an existing file
                written.append(path)
                handle.write(data)
    except OSError:
        for path in written:  # no half set, no half file
            os.remove(path)
        raise
    row.exported = written
    return written


def export_batch(rows, source, out_folder, today=None, incomplete=False):
    """Export every Ready patient who is not exported yet; with incomplete also
    the ones who Need fields. Returns [(row, problem)] for the ones that could
    not be saved."""
    problems = []
    for row in rows:
        if row.status not in ((READY, NEEDS_FIELDS) if incomplete else (READY,)) or row.exported:
            continue
        try:
            export_row(row, source, out_folder, today, incomplete)
        except Exception as error:
            problems.append((row, f"Could not be saved ({type(error).__name__})."))
    return problems


# --- Command line -----------------------------------------------------------


def main(argv: Optional[List[str]] = None):
    parser = argparse.ArgumentParser(description="Imagen batch: BV and EV PDFs for one carrier.")
    parser.add_argument("--carrier", required=True, choices=[key for key, _ in carrier_choices()])
    parser.add_argument("--excel", required=True)
    parser.add_argument("--pdfs", required=True, help="folder with the PDFs")
    parser.add_argument("--out", help="export folder; without it nothing is saved")
    parser.add_argument("--verified-by", default="", help="one name, or several with commas "
                        "between them to share the patients equally")
    parser.add_argument("--date-verified", default="", help="MM/DD/YYYY, today if left out")
    parser.add_argument("--network", default="", help="In or Out. Required for Guardian and Principal; for the others it is "
                        "used when the PDF does not print it")
    parser.add_argument("--check-only", action="store_true", help="only match the PDFs")
    args = parser.parse_args(argv)
    source = args.carrier
    try:
        if args.date_verified and not form._format_mmddyyyy(args.date_verified):
            raise BatchError("Date Verified must be MM/DD/YYYY.")
        if not args.check_only:
            network_label(source, args.network)
        rows = read_allocation(args.excel)
        unused = match_pdfs(rows, args.pdfs, source)
        for row in rows:
            print(f"{row.status:<15} {row.patient}  {row.message}".rstrip())
        for name in unused:
            print(f"{'PDF not used':<15} {name}")
        if args.check_only:
            return 0
        print("\nReading...")
        read_batch(
            rows, source, args.network, args.verified_by, args.date_verified,
            on_progress=lambda row, done, total: print(
                f"  {done}/{total} {row.status:<13} {row.patient}", flush=True
            ),
        )
        problems = export_batch(rows, source, args.out) if args.out else []
    except BatchError as error:
        print(error, file=sys.stderr)
        return 1
    print()
    for row in rows:
        print(f"{row.status:<15} {row.patient}")
        for label, items in (("BV needs", row.missing_bv), ("EV needs", row.missing_ev)):
            if items:
                print(f"    {label}: {', '.join(items)}")
        for text in [row.message] + row.warnings:
            if text:
                print(f"    {text}")
        for path in row.exported:
            print(f"    Saved: {path}")
    for row, problem in problems:
        print(f"{row.patient}: {problem}")
    return 1 if problems else 0


if __name__ == "__main__":
    multiprocessing.freeze_support()
    sys.exit(main())
