"""Imagen batch engine. All names, dates and IDs here are made up."""

import contextlib
import datetime
import io
import logging
import os
import sys
import tempfile
import unittest
from unittest import mock
from urllib.parse import urlencode

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import imagen_batch as batch  # noqa: E402
import imagen_row_form as form  # noqa: E402

HEADERS = ["Patient Name", "(PMS) Payer", "Link"]
DAY = datetime.date(2026, 1, 2)


def link(name, **extra):
    values = {
        "patient_name": name, "patient_dob": "01/15/2010",
        "subscriber_name": "Doe, John", "subscriber_dob": "03/02/1980",
        "pms_subscriber_id": "12345", "pms_payer": "Some Other Payer",
        "appointment_date": "10/06/2026", "provider_name": "Dr. Smith",
        "location": "Main & North Office", "pms_patient_id": "678",
    }
    values.update(extra)
    return "http://localhost:5002/?" + urlencode({k: v for k, v in values.items() if v})


def write_excel(path, sheets):
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.remove(workbook.active)
    for title, rows in sheets.items():
        sheet = workbook.create_sheet(title)
        for row in rows:
            sheet.append(row)
    workbook.save(path)


def pdf_bytes(lines):
    from reportlab.pdfgen import canvas

    out = io.BytesIO()
    page = canvas.Canvas(out)
    for number, line in enumerate(lines):
        page.drawString(40, 800 - 16 * number, line)
    page.save()
    return out.getvalue()


def crash_for_bad(path, source, link_values, network=""):
    """Stands in for read_patient_pdf: "bad" takes its whole process down."""
    if "bad" in os.path.basename(path):
        os._exit(1)
    return {"values": dict(link_values), "plan_notes": [], "warnings": [], "typed_network": False}


class BatchTestCase(unittest.TestCase):
    def setUp(self):
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.folder = holder.name
        self.excel = os.path.join(self.folder, "allocation.xlsx")
        self.pdfs = os.path.join(self.folder, "pdfs")
        os.mkdir(self.pdfs)

    def rows_for(self, *names):
        return [
            batch.BatchRow(n, f"row {n}", batch.values_from_link(link(name)))
            for n, name in enumerate(names, 1)
        ]

    def add_pdfs(self, *names, content=b"%PDF"):
        for name in names:
            with open(os.path.join(self.pdfs, name), "wb") as handle:
                handle.write(content)

    def ready_row(self, source="metlife", **changes):
        row = self.rows_for("Doe, Jane")[0]
        row.values = {key: "x" for key in form.ALL_FORM_FIELD_KEYS}
        row.values.update({key: text for key, text in row.link_values.items() if text})
        row.values.update({"pms_payer": "MetLife", **changes})
        batch.check_row(row, source)
        return row


class AllocationTest(BatchTestCase):
    def test_reads_link_values_and_ignores_the_payer(self):
        write_excel(self.excel, {"A": [HEADERS, ["Doe, Jane", "Whatever", link("Doe, Jane")]]})
        row, = batch.read_allocation(self.excel)
        self.assertEqual(row.patient, "Doe, Jane")
        self.assertEqual(row.link_values["location"], "Main & North Office")
        self.assertEqual(row.link_values["appointment_date"], "10/06/2026")
        self.assertEqual(row.link_values["pms_payer"], "")

    def test_reads_hyperlinks_and_formulas(self):
        write_excel(self.excel, {"A": [
            HEADERS, ["", "", "Open"], ["", "", f'=HYPERLINK("{link("Roe, Ann")}","Open")'],
        ]})
        from openpyxl import load_workbook

        workbook = load_workbook(self.excel)
        workbook["A"]["C2"].hyperlink = link("Doe, Jane")
        workbook.save(self.excel)
        self.assertEqual(
            [row.patient for row in batch.read_allocation(self.excel)], ["Doe, Jane", "Roe, Ann"]
        )

    def test_same_link_in_two_sheets_counts_once(self):
        one, two = link("Doe, Jane"), link("Roe, Ann")
        write_excel(self.excel, {
            "Agent": [HEADERS, ["Doe, Jane", "", one]],
            "All": [HEADERS, ["Doe, Jane", "", one], ["Roe, Ann", "", two]],
            "Summary": [["Agent", "Count"], ["A", 2]],
        })
        self.assertEqual(
            [row.patient for row in batch.read_allocation(self.excel)], ["Doe, Jane", "Roe, Ann"]
        )

    def test_row_without_usable_link_is_listed(self):
        write_excel(self.excel, {"A": [
            HEADERS, ["Doe, Jane", "", None], ["Roe, Ann", "", "http://localhost:5002/"],
            [None, None, None], ["Poe, Al", "", link("Poe, Al")],
        ]})
        rows = batch.read_allocation(self.excel)
        self.assertEqual([row.status for row in rows], [batch.BAD_LINK, batch.BAD_LINK, ""])
        self.assertEqual([row.patient for row in rows], ["Doe, Jane", "Roe, Ann", "Poe, Al"])

    def test_problems_with_the_file(self):
        write_excel(self.excel, {"A": [["Patient Name"], ["Doe, Jane"]]})
        with self.assertRaisesRegex(batch.BatchError, "No Link column"):
            batch.read_allocation(self.excel)
        with self.assertRaisesRegex(batch.BatchError, ".xlsx"):
            batch.read_allocation("allocation.csv")
        broken = os.path.join(self.folder, "broken.xlsx")
        with open(broken, "w") as handle:
            handle.write("not an Excel file")
        with self.assertRaisesRegex(batch.BatchError, "cannot be read"):
            batch.read_allocation(broken)


class MatchingTest(BatchTestCase):
    def match(self, names, files):
        self.add_pdfs(*files)
        rows = self.rows_for(*names)
        unused = batch.match_pdfs(rows, self.pdfs, "metlife")
        return [(row.status, os.path.basename(row.pdf_path)) for row in rows], unused

    def test_name_alone_and_name_with_any_payer(self):
        found, unused = self.match(
            ["Doe, Jane", "Roe, Ann", "Poe, Al", "Lee, Bo"],
            ["doe,  JANE.pdf", "Roe, Ann - Anything.pdf", "Poe, Al MetLife.PDF", "Lee, Bo-MetLife.pdf"],
        )
        self.assertEqual([status for status, _name in found], [batch.MATCHED] * 4)
        self.assertEqual(unused, [])

    def test_longer_name_wins(self):
        found, _unused = self.match(
            ["Doe, Jo", "Doe, Jo Ann"], ["Doe, Jo - MetLife.pdf", "Doe, Jo Ann - MetLife.pdf"]
        )
        self.assertEqual(found, [
            (batch.MATCHED, "Doe, Jo - MetLife.pdf"), (batch.MATCHED, "Doe, Jo Ann - MetLife.pdf"),
        ])

    def test_longer_name_in_the_file_is_not_guessed(self):
        for name in ("Doe, Jo Ann - MetLife.pdf", "Doe, Jo-Ann.pdf"):
            with self.subTest(name):
                self.assertEqual(batch._file_fit(batch._name_key(name[:-4]), "doe, jo", {"metlife"}), "maybe")
        found, unused = self.match(["Doe, Jo"], ["Doe, Jo Ann - MetLife.pdf"])
        self.assertEqual((found, unused), ([(batch.NEEDS_CHOICE, "")], []))

    def test_same_name_twice_and_two_pdfs_need_a_choice(self):
        found, _unused = self.match(
            ["Doe, Jane", "Doe, Jane", "Roe, Ann"],
            ["Doe, Jane.pdf", "Roe, Ann.pdf", "Roe, Ann - MetLife.pdf"],
        )
        self.assertEqual([status for status, _name in found], [batch.NEEDS_CHOICE] * 3)

    def test_missing_unused_and_other_files(self):
        found, unused = self.match(
            ["Doe, Jane"], ["Doe, Janet.pdf", "._Doe, Jane.pdf", "Doe, Jane.docx"]
        )
        self.assertEqual((found, unused), ([(batch.MISSING_PDF, "")], ["Doe, Janet.pdf"]))

    def test_accents_from_a_mac(self):
        found, _unused = self.match(["Pe\u00f1a, Jos\u00e9"], ["Pen\u0303a, Jose\u0301.pdf"])
        self.assertEqual(found[0][0], batch.MATCHED)

    def test_user_chooses(self):
        self.add_pdfs("Doe, Jane.pdf")
        row, _other = rows = self.rows_for("Doe, Jane", "Doe, Jane")
        batch.match_pdfs(rows, self.pdfs, "metlife")
        batch.choose_pdf(row, row.candidates[0])
        self.assertEqual(row.status, batch.MATCHED)


class ReadingTest(BatchTestCase):
    def test_network_status(self):
        for source in ("guardian", "principal"):
            with self.assertRaisesRegex(batch.BatchError, "In or Out"):
                batch.network_label(source, "")
            self.assertEqual(batch.network_label(source, "out"), "Out-of-Network")
        self.assertEqual(batch.network_label("dd_wi", ""), "")
        self.assertEqual(batch.network_label("dd_wi", "in"), "In-Network")
        with self.assertRaises(batch.BatchError):
            batch.network_label("dd_wi", "maybe")

    def read_with(self, source, network, printed):
        path = os.path.join(self.pdfs, "a.pdf")
        self.add_pdfs("a.pdf")
        found = {"provider_network_status": printed} if printed else {}
        reader = mock.Mock(return_value=("some text", found))
        with mock.patch.object(form, "pdf_reader_for_source", return_value=reader) as chosen:
            result = batch.read_patient_pdf(
                path, source, batch.values_from_link(link("Doe, Jane")), network
            )
        return result, chosen.call_args[0][1]

    def test_batch_network_only_fills_what_the_pdf_does_not_print(self):
        result, used = self.read_with("dd_wi", "In-Network", "")
        self.assertEqual(result["values"]["provider_network_status"], "In-Network")
        self.assertEqual((result["typed_network"], used), (True, ""))
        result, _used = self.read_with("dd_wi", "In-Network", "PPO")
        self.assertEqual(result["values"]["provider_network_status"], "PPO")
        self.assertFalse(result["typed_network"])
        _result, used = self.read_with("guardian", "Out-of-Network", "")
        self.assertEqual(used, "out")

    def test_payer_is_the_carrier(self):
        result, _used = self.read_with("metlife", "", "")
        self.assertEqual(result["values"]["pms_payer"], "MetLife")

    def test_patient_name_check(self):
        text = "Benefits for JANE DOE " + "coverage " * 20
        check = batch._patient_name_warning
        self.assertEqual(check("metlife", "Doe, Jane", text), "")
        self.assertIn("not found", check("metlife", "Roe, Ann", text))
        self.assertIn("could not be checked", check("metlife", "Doe, Jane", "scan"))
        self.assertIn("could not be checked", check("denticon", "Doe, Jane", text))

    def test_one_broken_pdf_does_not_stop_the_others(self):
        good = pdf_bytes(["Benefits for Jane Doe"] + ["Plan information"] * 10)
        self.add_pdfs("Doe, Jane.pdf", content=good)
        self.add_pdfs("Roe, Ann.pdf", content=b"broken")
        rows = self.rows_for("Doe, Jane", "Roe, Ann", "Poe, Al")
        batch.match_pdfs(rows, self.pdfs, "metlife")
        seen = []
        batch.read_batch(
            rows, "metlife", verified_by="Tester", date_verified="01/02/2026", workers=2,
            on_progress=lambda row, done, total: seen.append((done, total)),
        )
        self.assertEqual(
            [row.status for row in rows], [batch.NEEDS_FIELDS, batch.FAILED, batch.MISSING_PDF]
        )
        self.assertEqual(seen, [(1, 2), (2, 2)])
        self.assertEqual(rows[0].values["verified_by"], "Tester")
        self.assertEqual(rows[0].values["date_verified"], "01/02/2026")
        self.assertNotIn("Verified By", rows[0].missing_bv)
        self.assertNotIn("Roe", rows[1].message)

    def test_a_crash_only_fails_its_own_pdf(self):
        self.add_pdfs("Doe, Jane.pdf", "Roe, Ann - bad.pdf", "Poe, Al.pdf")
        rows = self.rows_for("Doe, Jane", "Roe, Ann", "Poe, Al")
        batch.match_pdfs(rows, self.pdfs, "metlife")
        with mock.patch.object(batch, "read_patient_pdf", crash_for_bad):
            batch.read_batch(rows, "metlife", workers=2)
        self.assertEqual(
            [row.status for row in rows], [batch.NEEDS_FIELDS, batch.FAILED, batch.NEEDS_FIELDS]
        )

    def test_cancel_before_start_keeps_rows_matched(self):
        self.add_pdfs("Doe, Jane.pdf")
        rows = self.rows_for("Doe, Jane")
        batch.match_pdfs(rows, self.pdfs, "metlife")
        batch.read_batch(rows, "metlife", cancelled=lambda: True)
        self.assertEqual(rows[0].status, batch.MATCHED)

    def test_same_values_as_the_web_form(self):
        from excel_comparison import app

        content = pdf_bytes([
            "Plan ID 56910 Group No 445566", "Payer ID: 65978", "Annual Max Amount: $1500",
            "Preventative: 100%", "Benefits for Jane Doe",
        ])
        self.add_pdfs("Doe, Jane.pdf", content=content)
        path = os.path.join(self.pdfs, "Doe, Jane.pdf")
        values = batch.values_from_link(link("Doe, Jane"))
        for source in ("denticon", "metlife", "dd_wi", "ucci"):
            with self.subTest(source):
                payer = form.PDF_SOURCE_PAYERS.get(source, "")
                response = app.test_client().post("/imagen-row/extract-pdf", data={
                    **values, "pms_payer": payer, "pms_payer_link": "X", "pdf_source": source,
                    "pdf": (io.BytesIO(content), "Doe, Jane - X.pdf"),
                })
                self.assertEqual(response.status_code, 200)
                result = batch.read_patient_pdf(path, source, values)
                self.assertEqual(result["values"], response.get_json()["values"])
                self.assertEqual(result["plan_notes"], response.get_json()["plan_notes"])


class ReviewAndExportTest(BatchTestCase):
    def test_required_fields(self):
        self.assertEqual(self.ready_row().status, batch.READY)
        self.assertEqual(self.ready_row(plan_id="").status, batch.READY)
        row = self.ready_row(crowns_downgrade="")
        self.assertEqual((row.status, row.missing_ev), (batch.NEEDS_FIELDS, []))
        self.assertEqual(row.missing_bv, ["Crowns Downgrade:"])

    def test_plan_notes_are_required_for_bv(self):
        row = self.ready_row(endo_d3310_limitations="")
        row.plan_notes = [{
            "category": "Endodontics", "field": "endo_d3310_limitations",
            "label": "Endo D3310 Limitations",
        }]
        batch.check_row(row, "metlife")
        self.assertEqual(row.missing_bv, ["Endo D3310 Limitations"])
        batch.save_values(row, "metlife", {**row.values, "endo_d3310_limitations": "Once"})
        self.assertEqual(row.status, batch.READY)

    def test_exported_once_until_it_changes(self):
        row = self.ready_row()
        for expected in (3, 3):
            self.assertEqual(batch.export_batch([row], "metlife", self.folder, DAY), [])
            self.assertEqual(len(os.listdir(os.path.dirname(row.exported[0]))), expected)
        batch.save_values(row, "metlife", dict(row.values))
        self.assertTrue(row.exported)
        batch.save_values(row, "metlife", {**row.values, "basic": "80%"})
        self.assertEqual((row.status, row.exported), (batch.READY, []))

    def test_verified_by_is_shared_equally(self):
        self.assertEqual(batch.verifier_names(" Ann ,, bob  lee,ANN, "), ["Ann", "bob lee"])
        self.assertEqual(batch.verifier_names(" , "), [])
        rows = [batch.BatchRow(n, "", {"patient_name": f"P {n}"}) for n in range(8)]
        good = {"values": {}, "typed_network": False, "plan_notes": [], "warnings": []}

        def read(row, result=good):
            # A new verifier each time, as after closing and opening the app.
            verifier = batch.share_verifiers("Ann, Bob, Cy", rows)
            batch._apply_result(row, "metlife", result, verifier, "01/02/2026")
            return row.values.get("verified_by")

        def counts():
            names = [row.values.get("verified_by") for row in rows]
            return [names.count(name) for name in ("Ann", "Bob", "Cy")]

        self.assertEqual([read(row) for row in rows[:4]], ["Ann", "Bob", "Cy", "Ann"])
        self.assertEqual(read(rows[1]), "Bob")  # read again
        read(rows[4], {"error": "bad PDF"})  # takes no turn
        for row in rows[4:]:
            read(row)
        self.assertEqual(counts(), [3, 3, 2])

    def test_fill_by_hand(self):
        row = self.rows_for("Doe, Jane")[0]
        with self.assertRaises(batch.BatchError):
            batch.fill_by_hand(row, "metlife")
        row.status = batch.FAILED
        batch.fill_by_hand(row, "metlife", "Tester", "2026-01-02")
        self.assertEqual(row.status, batch.NEEDS_FIELDS)
        self.assertEqual(row.values["pms_payer"], "MetLife")
        self.assertEqual(row.values["date_verified"], "01/02/2026")
        self.assertIn("Basic", row.missing_bv)

    def test_export_names_and_never_overwrites(self):
        row = self.ready_row()
        first = batch.export_row(row, "metlife", self.folder, DAY)
        base = os.path.join(self.folder, "2026-01-02 - MetLife")
        self.assertEqual(first, [
            os.path.join(base, "Doe, Jane-MetLife-678-BV.pdf"),
            os.path.join(base, "Doe, Jane-MetLife-678-EV.pdf"),
            os.path.join(base, "Doe, Jane-MetLife-678-Plan Build.txt"),
        ])
        with open(first[0], "rb") as handle:
            before = handle.read()
        self.assertTrue(before.startswith(b"%PDF"))
        os.remove(first[1])
        second = batch.export_row(row, "metlife", self.folder, DAY)
        self.assertEqual(
            [os.path.basename(path) for path in second],
            ["Doe, Jane-MetLife-678-BV (2).pdf", "Doe, Jane-MetLife-678-EV (2).pdf",
             "Doe, Jane-MetLife-678-Plan Build (2).txt"],
        )
        with open(first[0], "rb") as handle:
            self.assertEqual(handle.read(), before)

    def test_only_ready_patients_and_one_problem_does_not_stop_the_rest(self):
        rows = [self.ready_row(), self.ready_row(basic=""), self.ready_row(pms_patient_id="9")]
        real = form.build_output_pdf_bytes

        def build(values, **kwargs):
            if values["pms_patient_id"] == "678":
                raise ValueError("Doe, Jane")
            return real(values, **kwargs)

        with mock.patch.object(form, "build_output_pdf_bytes", build):
            problems = batch.export_batch(rows, "metlife", self.folder, DAY)
        self.assertEqual([row for row, _text in problems], [rows[0]])
        self.assertNotIn("Doe", problems[0][1])
        self.assertEqual([len(row.exported) for row in rows], [0, 0, 3])
        with self.assertRaises(batch.BatchError):
            batch.export_row(rows[1], "metlife", self.folder)

    def test_folder_names_are_safe_for_windows(self):
        for source, _label in batch.carrier_choices():
            self.assertNotRegex(batch.carrier_name(source), r'[\\/:*?"<>|]|[. ]$')


class CommandLineTest(BatchTestCase):
    def test_check_only(self):
        write_excel(self.excel, {"A": [HEADERS, ["Doe, Jane", "", link("Doe, Jane")]]})
        self.add_pdfs("Doe, Jane.pdf", "Roe, Ann.pdf")
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = batch.main([
                "--carrier", "metlife", "--excel", self.excel, "--pdfs", self.pdfs, "--check-only",
            ])
        self.assertEqual(code, 0)
        self.assertRegex(out.getvalue(), r"Matched +Doe, Jane\nPDF not used +Roe, Ann.pdf")

    def test_problem_is_one_plain_line(self):
        error = io.StringIO()
        with contextlib.redirect_stderr(error):
            code = batch.main([
                "--carrier", "guardian", "--excel", self.excel, "--pdfs", self.pdfs,
            ])
        self.assertEqual(code, 1)
        self.assertIn("needs Provider Network Status", error.getvalue())


if __name__ == "__main__":
    logging.disable(logging.CRITICAL)
    unittest.main()
