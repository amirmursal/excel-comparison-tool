"""Does this computer have all that the batch needs? Uses made-up data only."""

import io
import os
import tempfile
import time

import imagen_batch
import imagen_row_form as form
from desktop.editions import IMAGEN

OCR_TEXT = "IMAGEN BATCH TEST 2026"


def _picture_pdf(lines):
    """A PDF page that is only a picture, like a scanned print."""
    from PIL import Image, ImageDraw, ImageFont
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    picture = Image.new("RGB", (1700, 2200), "white")
    draw = ImageDraw.Draw(picture)
    font = ImageFont.load_default(size=48)
    for number, line in enumerate(lines):
        draw.text((120, 120 + 80 * number), line, fill="black", font=font)
    out = io.BytesIO()
    page = canvas.Canvas(out, pagesize=(612, 792))
    page.drawImage(ImageReader(picture), 0, 0, 612, 792)
    page.save()
    return picture, out.getvalue()


def check_carriers(edition):
    choices = imagen_batch.carrier_choices(form.FORM_PAGES[edition.page])
    count = sum(bool(form.mapped_pdf_source(source)) for source, _label in choices)
    if count < edition.min_carriers:
        raise RuntimeError(f"only {count} carriers were found")
    return f"{count} carriers"


def check_ocr(edition):
    import pytesseract

    picture, _pdf = _picture_pdf([OCR_TEXT])
    text = " ".join(pytesseract.image_to_string(picture).split())
    if text != OCR_TEXT:
        raise RuntimeError(f"read {text!r}")
    return f"Tesseract {str(pytesseract.get_tesseract_version()).split()[0]}"


def check_output_pdf(edition):
    import pdfplumber

    values = {key: "x" for key in form.ALL_FORM_FIELD_KEYS}
    values["patient_name"] = "Doe, Jane"
    for variant in ("bv", "ev"):
        data = form.build_output_pdf_bytes(values, variant=variant, source=edition.test_source)
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            if "Doe, Jane" not in (pdf.pages[0].extract_text() or ""):
                raise RuntimeError(f"the {variant.upper()} PDF is not right")
    return "BV and EV"


def check_batch(edition):
    """Four scanned pages at once, each read in its own process."""
    names = ["Doe, Jane", "Roe, Ann", "Poe, Al", "Lee, Kim"]
    with tempfile.TemporaryDirectory() as folder:
        rows = []
        for number, name in enumerate(names, 1):
            last, first = name.split(", ")
            lines = [f"Benefits for {first} {last}"] + ["Plan information for this patient"] * 20
            with open(os.path.join(folder, f"{name}.pdf"), "wb") as handle:
                handle.write(_picture_pdf(lines)[1])
            rows.append(imagen_batch.BatchRow(number, "", {"patient_name": name}))
        imagen_batch.match_pdfs(rows, folder, edition.test_source)
        imagen_batch.read_batch(rows, edition.test_source)
        for row in rows:
            if row.status != imagen_batch.NEEDS_FIELDS or row.warnings:
                raise RuntimeError(row.message or "; ".join(row.warnings) or row.status)
    return f"4 PDFs, {imagen_batch.default_workers()} at a time"


def check_screens(edition):
    """A made-up patient through every screen: start, process, review, export."""
    from openpyxl import Workbook

    from desktop.server import create_app
    from desktop.session import Session

    with tempfile.TemporaryDirectory() as folder:
        excel, out = os.path.join(folder, "a.xlsx"), os.path.join(folder, "out")
        os.mkdir(out)
        book = Workbook()
        book.active.append(["Link"])
        book.active.append(["http://localhost/?patient_name=Doe%2C+Jane&pms_patient_id=1"])
        book.save(excel)
        with open(os.path.join(folder, "Doe, Jane.pdf"), "wb") as handle:
            handle.write(_picture_pdf(["Benefits for Jane Doe"] * 10)[1])
        session = Session(os.path.join(folder, "work"))
        app = create_app(session, lambda kind: out, edition=edition)
        client = app.test_client()
        base = {"base_url": "http://127.0.0.1"}

        def step(answer, *expected):
            if answer.status_code not in (expected or (200,)):
                raise RuntimeError(f"{answer.request.path}: {answer.status_code}")
            return answer

        step(client.get("/?key=" + app.config["KEY"], **base), 302)
        step(client.get("/", **base))
        step(client.post("/start", json={
            "source": edition.test_source, "verified_by": "Test", "date_verified": "2026-01-02",
            "excel": excel, "pdfs": folder,
        }, **base))
        step(client.get("/batch", **base))
        step(client.post("/process", **base))
        session.worker.join(120)
        step(client.get("/rows/1", **base))
        values = {key: "x" for key in form.ALL_FORM_FIELD_KEYS}
        values.update(
            patient_name="Doe, Jane", appointment_date="01/02/2026",
            effective_date_of_plan="01/02/2026", date_verified="01/02/2026",
        )
        step(client.post("/rows/1/save", data=values, **base))
        result = step(client.post("/export", **base)).get_json()["result"]
        if result["saved"] != 1 or len(os.listdir(result["folder"])) != 3:
            raise RuntimeError("the export is not complete")
        result = step(client.post("/export-missing", **base)).get_json()["result"]
        if not os.path.isfile(result["file"]):
            raise RuntimeError("the missing data Excel was not saved")
    return "start, process, review and export"


CHECKS = (
    ("Carrier mappings", check_carriers),
    ("Read text from a picture (OCR)", check_ocr),
    ("Create the output PDFs", check_output_pdf),
    ("Read several PDFs at once", check_batch),
    ("All screens", check_screens),
)


def run_checks(edition=IMAGEN):
    results = []
    for title, check in CHECKS:
        started = time.monotonic()
        try:
            detail, passed = check(edition), True
        except Exception as error:
            detail, passed = f"{type(error).__name__}: {error}", False
        results.append({
            "title": title, "passed": passed, "detail": detail,
            "seconds": round(time.monotonic() - started, 1),
        })
    return results
