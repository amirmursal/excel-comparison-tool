"""The missing data Excel of the desktop app. All patients are made up."""

import json
import os
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
for folder in (ROOT, os.path.join(ROOT, "tests")):
    if folder not in sys.path:
        sys.path.insert(0, folder)

from openpyxl import load_workbook  # noqa: E402

import imagen_batch as batch  # noqa: E402
import test_desktop_screens as screens  # noqa: E402
from desktop import missing_excel  # noqa: E402
from test_imagen_batch import HEADERS, link, write_excel  # noqa: E402


def read_some(rows, source, **kwargs):
    """Roe's PDF has an empty field, a "bad" PDF fails, the others are complete."""
    for row in rows:
        if "bad" in row.pdf_path:
            row.status, row.message = batch.FAILED, "This PDF could not be read."
            continue
        row.values = screens.complete(
            row.patient, group_name="" if "Roe" in row.patient else "Acme",
            exam="" if "Roe" in row.patient else "x",  # only BV needs it
        )
        batch.check_row(row, source)


class MissingExcelTest(screens.ScreensCase):
    def setUp(self):
        super().setUp()
        for target, name, value in (
            (batch, "read_batch", lambda rows, source, *args, **kw: read_some(rows, source)),
            (missing_excel, "dropbox_folders", lambda: [(self.folder, self.folder)]),
        ):
            patcher = mock.patch.object(target, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def start(self, headers=HEADERS, extra=()):
        self.names = ("Doe, Jane", "Roe, Ann", "Poe, Al", "Lee, Kim")
        rows = [[n, "", link(n)] + list(extra) for n in self.names]
        write_excel(self.excel, {
            "Agent": [headers] + rows, "All": [headers, rows[1], rows[0]], "Notes": [["Hello"]],
        })
        self.add_pdfs("Doe, Jane.pdf", "Roe, Ann.pdf", "Poe, Al - bad.pdf")
        self.post("/start", {
            "source": "metlife", "verified_by": "Tester", "date_verified": "2026-01-02",
            "excel": self.excel, "pdfs": self.pdfs,
        })

    def cells(self, path, sheet="Agent"):
        """{patient: {title: cell}}"""
        rows = list(load_workbook(path)[sheet].iter_rows())
        titles = [cell.value for cell in rows[0]]
        return {row[0].value: dict(zip(titles, row)) for row in rows[1:]}

    def test_all_patients_with_remark_and_links(self):
        self.start()
        self.process()
        before = open(self.excel, "rb").read()
        result = self.post("/export-missing")["result"]
        self.assertEqual(
            {k: v for k, v in result.items() if k != "file"},
            {"missing": 1, "without_pdf": 2, "problems": 0, "dropbox": True},
        )
        self.assertEqual(open(self.excel, "rb").read(), before)
        self.assertEqual(self.statuses(), ["Exported", "Exported, IBV", "Failed", "Missing PDF"])
        agent = self.cells(result["file"])
        self.assertEqual(tuple(agent), self.names)
        self.assertEqual(
            {name: cells["Remark"].value for name, cells in agent.items()},
            {"Doe, Jane": None, "Roe, Ann": "IBV", "Poe, Al": None, "Lee, Kim": None},
        )
        self.assertEqual(
            [cells["Missing field count"].value for cells in agent.values()], [0, 2, None, None]
        )
        self.assertEqual(
            list(agent["Roe, Ann"])[-4:],
            ["Remark", "Missing field count", "PDF Location", "PDF Location EV"],
        )
        roe = agent["Roe, Ann"]
        self.assertEqual(roe["Link"].value, link("Roe, Ann"))
        self.assertTrue(roe["PDF Location"].value.endswith("-BV.pdf"))
        self.assertTrue(roe["PDF Location EV"].value.endswith("-EV.pdf"))
        url = roe["PDF Location"].hyperlink.target
        self.assertTrue(url.startswith("https://www.dropbox.com/home/out/"), url)
        self.assertIn("?preview=Roe%2C%20Ann-MetLife-678-BV.pdf", url)
        self.assertIsNone(agent["Poe, Al"]["PDF Location"].value)
        texts = [n for n in os.listdir(os.path.dirname(result["file"])) if n.endswith(".txt")]
        self.assertEqual(
            sorted(texts),
            ["Doe, Jane-MetLife-678-Plan Build.txt", "Roe, Ann-MetLife-678-Plan Build.txt"],
        )
        # The same patient in a second sheet; a sheet without links stays as it is.
        self.assertEqual(self.cells(result["file"], "All")["Roe, Ann"]["Remark"].value, "IBV")
        self.assertEqual(load_workbook(result["file"])["Notes"].max_column, 1)

    def test_own_remark_column_is_used(self):
        self.start(HEADERS + ["REMARK"], ["Workable"])
        self.process()
        agent = self.cells(self.post("/export-missing")["result"]["file"])
        self.assertNotIn("Remark", agent["Roe, Ann"])
        self.assertEqual(agent["Roe, Ann"]["REMARK"].value, "IBV")
        self.assertEqual(agent["Doe, Jane"]["REMARK"].value, "Workable")

    def test_filled_later_is_exported_again_without_ibv(self):
        self.start()
        self.process()
        first = self.post("/export-missing")["result"]["file"]
        self.assertTrue(os.path.exists(self.session.batch_file))
        roe = self.session.rows[1]
        answer = self.client.post(
            f"/rows/{roe.row_id}/save", data={**roe.values, "group_name": "Acme", "exam": "x"}, **screens.HERE
        )
        self.assertEqual(answer.get_json()["status"], "Ready")
        second = self.post("/export-missing")["result"]
        self.assertEqual((second["missing"], second["file"] != first), (0, True))
        cells = self.cells(second["file"])["Roe, Ann"]
        self.assertIsNone(cells["Remark"].value)
        self.assertEqual(cells["Missing field count"].value, 0)
        self.assertTrue(cells["PDF Location"].value.endswith("-BV (2).pdf"))
        self.assertEqual(self.cells(first)["Roe, Ann"]["Remark"].value, "IBV")

    def test_normal_export_still_skips_empty_fields(self):
        self.start()
        self.process()
        self.assertEqual(self.post("/export")["result"]["saved"], 1)
        self.assertEqual(self.statuses()[:2], ["Exported", "Needs fields"])

    def test_problems(self):
        self.start()
        self.assertIn("Process", self.post("/export-missing", code=400)["error"])
        self.process()
        write_excel(self.excel, {"Agent": [HEADERS] + [
            [n, "", link(n)] for n in ("Roe, Ann", "Doe, Jane", "Poe, Al", "Lee, Kim")
        ]})
        self.assertIn("changed", self.post("/export-missing", code=400)["error"])
        os.remove(self.excel)
        self.assertIn("moved", self.post("/export-missing", code=400)["error"])

    def test_links(self):
        pdf = os.path.join(self.folder, "Top", "Me", "A & B", "Doe, #1.pdf")
        top, mine = os.path.join(self.folder, "Top"), os.path.join(self.folder, "Top", "Me")
        name = "?preview=Doe%2C%20%231.pdf"
        for folders, expected in (
            ([(mine, mine)], "https://www.dropbox.com/home/A%20%26%20B" + name),
            ([(mine, top)], "https://www.dropbox.com/home/Me/A%20%26%20B" + name),
        ):
            self.assertEqual(missing_excel.pdf_link(pdf, folders), expected)
        self.assertTrue(missing_excel.pdf_link(pdf, []).startswith("file://"))

    def test_finds_the_dropbox_folder(self):
        os.mkdir(os.path.join(self.folder, "Dropbox"))
        with open(os.path.join(self.folder, "Dropbox", "info.json"), "w") as handle:
            json.dump({"business": {"path": "/T/Me", "root_path": "/T"}, "personal": {"path": "/P"}}, handle)
        env = {"APPDATA": self.folder, "LOCALAPPDATA": self.folder + "/none", "HOME": self.folder}
        with mock.patch.dict(os.environ, env):
            self.assertEqual(REAL_DROPBOX_FOLDERS(), [("/T/Me", "/T"), ("/P", "/P")])


REAL_DROPBOX_FOLDERS = missing_excel.dropbox_folders

if __name__ == "__main__":
    unittest.main()
