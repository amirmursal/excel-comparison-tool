"""Desktop screens and the saved batch. All names, dates and IDs are made up."""

import json
import os
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for folder in (ROOT, os.path.join(ROOT, "tests")):
    if folder not in sys.path:
        sys.path.insert(0, folder)

import imagen_batch as batch  # noqa: E402
import imagen_row_form as form  # noqa: E402
from desktop.server import create_app  # noqa: E402
from desktop.session import Session  # noqa: E402
from test_imagen_batch import HEADERS, BatchTestCase, link, write_excel  # noqa: E402

HERE = {"base_url": "http://127.0.0.1:5000"}


def complete(name="Doe, Jane", **changes):
    values = {key: "x" for key in form.ALL_FORM_FIELD_KEYS}
    values.update(
        patient_name=name, appointment_date="01/02/2026", effective_date_of_plan="01/02/2026",
        date_verified="01/02/2026", pms_patient_id="678", pms_payer="MetLife",
    )
    values.update(changes)
    return values


def fake_read(rows, source, network="", verified_by="", date_verified="", **kwargs):
    """Stands in for read_batch: every PDF is complete, "bad" ones fail."""
    for number, row in enumerate(rows, 1):
        if "bad" in row.pdf_path:
            row.status, row.message = batch.FAILED, "This PDF could not be read."
        else:
            row.values = complete(row.patient, provider_network_status=network or "In-Network")
            batch.check_row(row, source)
        if kwargs.get("on_progress"):
            kwargs["on_progress"](row, number, len(rows))


class ScreensCase(BatchTestCase):
    """An open app with its own folders; PDFs are not really read."""

    def setUp(self):
        super().setUp()
        self.work = os.path.join(self.folder, "work")
        self.out = os.path.join(self.folder, "out")
        os.mkdir(self.out)
        self.picked, self.opened = {"out": self.out}, []
        self.open_app()
        patcher = mock.patch.object(batch, "read_batch", fake_read)
        patcher.start()
        self.addCleanup(patcher.stop)

    def open_app(self):
        self.session = Session(self.work)
        app = create_app(self.session, self.picked.get, "1.2.3", self.opened.append)
        self.client = app.test_client()
        self.key = app.config["KEY"]
        self.client.get("/?key=" + self.key, **HERE)

    def post(self, url, data=None, code=200):
        answer = self.client.post(url, json=data or {}, **HERE)
        self.assertEqual(answer.status_code, code, answer.data[:300])
        return answer.get_json()

    def start(self, names=("Doe, Jane", "Roe, Ann"), files=None, source="metlife", **changes):
        write_excel(self.excel, {"A": [HEADERS] + [[n, "", link(n)] for n in names]})
        self.add_pdfs(*(files if files is not None else [f"{n}.pdf" for n in names]))
        self.post("/start", {
            "source": source, "verified_by": "Tester", "date_verified": "2026-01-02",
            "excel": self.excel, "pdfs": self.pdfs, **changes,
        })

    def process(self):
        self.post("/process")
        self.session.worker.join(10)

    def statuses(self):
        return [row["status"] for row in self.session.state()["rows"]]


class ScreensTest(ScreensCase):
    def test_needs_the_key_and_this_computer(self):
        app = create_app(self.session, self.picked.get)
        stranger = app.test_client()
        for url in ("/", "/state", "/batch", "/?key=wrong"):
            self.assertEqual(stranger.get(url, **HERE).status_code, 403, url)
        self.assertEqual(stranger.post("/close", **HERE).status_code, 403)
        self.assertEqual(self.client.get("/state", base_url="http://evil.example").status_code, 403)
        answer = self.client.get("/", **HERE)
        self.assertEqual((answer.status_code, answer.headers["Cache-Control"]), (200, "no-store"))

    def test_start_screen_problems(self):
        good = {
            "source": "metlife", "verified_by": "Tester", "date_verified": "2026-01-02",
            "excel": self.excel, "pdfs": self.pdfs,
        }
        for change, words in (
            ({"source": ""}, "carrier"), ({"verified_by": " "}, "Verified By"),
            ({"date_verified": ""}, "Date Verified"), ({"excel": ""}, "Excel"),
            ({"pdfs": ""}, "folder"), ({"source": "guardian"}, "In or Out"),
        ):
            with self.subTest(change):
                self.assertIn(words, self.post("/start", {**good, **change}, 400)["error"])

    def test_whole_batch(self):
        self.start()
        self.assertEqual(self.client.get("/", **HERE).headers["Location"], "/batch")
        self.assertIn(b"Doe, Jane", self.client.get("/batch", **HERE).data)
        self.process()
        self.assertEqual(self.statuses(), ["Ready", "Ready"])
        self.assertTrue(os.path.exists(self.session.batch_file))
        got = self.post("/export")
        self.assertEqual((got["result"]["saved"], got["result"]["problems"]), (2, 0))
        self.assertEqual(len(os.listdir(got["result"]["folder"])), 6)
        self.assertFalse(os.path.exists(self.session.batch_file))
        self.assertIn("ready", self.post("/export", code=400)["error"])
        self.post("/open-export")
        self.assertEqual(self.opened, [got["result"]["folder"]])
        self.post("/close")
        self.assertEqual(self.client.get("/batch", **HERE).headers["Location"], "/")
        self.assertTrue(os.path.exists(self.excel))
        self.assertEqual(self.session.settings, {"verified_by": "Tester", "out_folder": self.out})
        for name in os.listdir(self.work):
            with open(os.path.join(self.work, name)) as handle:
                self.assertNotIn("Doe", handle.read())

    def test_several_names_in_verified_by(self):
        self.assertIn("equally", self.client.get("/", **HERE).get_data(as_text=True))
        names = [f"Doe, P{n}" for n in range(5)]
        given = []

        def read(rows, source, network, verified_by, date_verified, **kwargs):
            for row in rows:
                row.values = complete(row.patient, verified_by=verified_by(row))
                batch.check_row(row, source)
                given.append(row.values["verified_by"])

        with mock.patch.object(batch, "read_batch", read):
            self.start(names, verified_by="Ann,Bob ,")
            self.process()
        self.assertEqual(given, ["Ann", "Bob", "Ann", "Bob", "Ann"])
        state = self.session.state()
        self.assertTrue(state["shared"])
        self.assertEqual([row["verified_by"] for row in state["rows"]], given)
        self.assertEqual(self.session.settings["verified_by"], "Ann, Bob")

    def test_no_export_folder_chosen(self):
        self.start()
        self.process()
        self.picked.clear()
        self.assertIsNone(self.post("/export")["result"])
        self.assertEqual(self.statuses(), ["Ready", "Ready"])

    def test_continue_after_closing_the_app(self):
        self.start(files=["Doe, Jane.pdf"])
        self.process()
        before = self.session.state()["rows"]
        self.open_app()
        page = self.client.get("/", **HERE).data
        self.assertIn(b"unfinished MetLife batch", page)
        self.assertNotIn(b"Roe", page)
        self.post("/resume")
        self.assertEqual(self.session.state()["rows"], before)
        self.assertEqual(self.session.verified_by, "Tester")
        self.open_app()
        self.post("/close")
        self.assertFalse(os.path.exists(self.session.batch_file))
        self.assertIsNone(self.session.saved())

    def test_damaged_copy_is_ignored(self):
        os.makedirs(self.work, exist_ok=True)
        for text in ("{", "[]", json.dumps({"source": "metlife"})):
            with open(self.session.batch_file, "w") as handle:
                handle.write(text)
            self.assertIsNone(self.session.saved())
            self.assertIn("cannot be opened", self.post("/resume", code=400)["error"])
            self.assertEqual(self.client.get("/", **HERE).status_code, 200)

    def test_missing_and_chosen_pdfs(self):
        self.start(names=("Doe, Jane", "Roe, Ann", "Poe, Al"), files=["Roe, Ann.pdf", "Roe, Ann - 2.pdf"])
        self.assertEqual(self.statuses(), [batch.MISSING_PDF, batch.NEEDS_CHOICE, batch.MISSING_PDF])
        self.add_pdfs("Doe, Jane.pdf", "scan.pdf")
        got = self.post("/look-again")
        self.assertEqual(got["unused"], ["scan.pdf"])
        self.post("/rows/2/pdf", {"name": "Roe, Ann - 2.pdf"})
        self.picked["pdf"] = os.path.join(self.pdfs, "scan.pdf")
        got = self.post("/rows/3/pdf")
        self.assertEqual(self.statuses(), [batch.MATCHED] * 3)
        self.assertEqual(got["unused"], [])
        self.assertEqual([row["pdf"] for row in got["rows"]], ["Doe, Jane.pdf", "Roe, Ann - 2.pdf", "scan.pdf"])
        self.post("/look-again")
        self.assertEqual(self.statuses(), [batch.MATCHED] * 3)
        self.process()
        self.assertIn("already read", self.post("/rows/1/pdf", code=400)["error"])

    def test_failed_pdf_can_be_filled_by_hand(self):
        self.start(files=["Doe, Jane - bad.pdf", "Roe, Ann.pdf"])
        self.process()
        self.assertEqual(self.statuses(), [batch.FAILED, batch.READY])
        self.assertEqual(self.client.get("/rows/1", **HERE).headers["Location"], "/batch")
        self.post("/rows/1/by-hand")
        self.assertEqual(self.client.get("/rows/1", **HERE).status_code, 200)

    def save(self, values, url="/rows/1/save"):
        answer = self.client.post(url, data=values, **HERE)
        self.assertEqual(answer.status_code, 200)
        return answer.get_json()

    def test_save_a_patient(self):
        self.start()
        self.process()
        self.assertEqual(self.save(complete(basic=""))["status"], batch.NEEDS_FIELDS)
        self.save(complete(basic="80%", manual_fields='["basic"]'))
        self.assertEqual(self.session.rows[0].values["_manual_fields"], ["basic"])
        self.post("/export")
        self.assertEqual(self.statuses(), ["Exported", "Exported"])
        self.save(complete(basic="70%"))
        self.assertEqual(self.statuses(), ["Ready", "Exported"])

    def test_in_or_out_changed_reads_the_pdf_again(self):
        self.start(source="guardian", network="In")
        self.process()
        changed = complete(provider_network_status="out")
        self.assertTrue(self.save(changed)["read_again"])
        self.assertEqual(self.session.rows[0].values["provider_network_status"], "In-Network")
        with mock.patch.object(batch, "read_batch", side_effect=fake_read) as read:
            self.assertFalse(self.save(changed, "/rows/1/save?read_again=1")["read_again"])
        self.assertEqual(read.call_args[0][2], "out")

    def test_patient_page_and_preview(self):
        self.start()
        self.process()
        row = self.session.rows[0]
        row.plan_notes = [{"category": "Endodontics", "field": "endo_d3310_limitations", "label": "Endo"}]
        row.warnings = ["</script><b>check"]
        page = self.client.get("/rows/1", **HERE).data.decode()
        self.assertEqual(page.count("</body>"), 1)
        self.assertNotIn("</script><b>check", page)
        # The bar uses these parts of the web form page.
        with self.client.application.app_context():
            web = form.render_page({})
        for name in (
            'id="imagen-row-form"', 'id="preview-modal"', 'id="preview-title"', 'id="pdf_source"',
            "function renderPlanNoteFields(", "function syncManualFields(", "const manualFields",
            "function showFieldValidation(", "let fieldValidationOn", "function formDataWithoutPdf(",
            "function setPreviewLoading(", "function showStatus(", "let previewObjectUrl",
            "const previewFrame", "const previewModal", "const statusEl", "const form ",
        ):
            self.assertIn(name, web)
        for variant in ("bv", "ev"):
            answer = self.client.post(f"/rows/1/preview/{variant}", data=complete(basic=""), **HERE)
            self.assertTrue(answer.data.startswith(b"%PDF"))
        self.post("/rows/1/open")
        self.assertEqual(self.opened, [os.path.join(self.pdfs, "Doe, Jane.pdf")])
        self.assertIn("not in the batch", self.post("/rows/99/open", code=400)["error"])

    def test_reading_that_stops_is_reported(self):
        self.start()
        with mock.patch.object(batch, "read_batch", side_effect=OSError("Doe, Jane")):
            self.process()
        problem = self.session.state()["problem"]
        self.assertIn("Press Process again", problem)
        self.assertNotIn("Doe", problem)


if __name__ == "__main__":
    unittest.main()
