"""The sample check of ./desktop.sh. All names and values are made up."""

import json
import os
import sys
import tempfile
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from tools import check_desktop as check  # noqa: E402


def result(**values):
    return {"status": "Ready", "values": values, "BV PDF": list(values.values())}


class CheckDesktopTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = folder.name

    def check(self, now, accept=False, problems=()):
        with mock.patch.object(check, "read_samples", return_value=(now, list(problems))):
            passed, lines = check.check_samples(accept, self.folder)
        return passed, "\n".join(lines)

    def test_folder_names(self):
        self.assertEqual(check.source_of("DD Toolkit"), "dd_toolkit")
        self.assertEqual(check.source_of("Denticon"), "denticon")
        self.assertEqual(check.source_of("DD WI"), "dd_wi")
        self.assertEqual(check.source_of("Nobody"), "")

    def test_changes_fail_until_accepted(self):
        before = {"DD WI/a.pdf": result(basic="80%"), "DD WI/b.pdf": result(basic="50%")}
        self.assertFalse(self.check(before)[0])  # nothing saved yet
        self.check(before, accept=True)
        self.assertTrue(self.check(before)[0])
        after = {"DD WI/a.pdf": result(basic="70%"), "DD WI/c.pdf": result()}
        passed, text = self.check(after)
        self.assertFalse(passed)
        self.assertIn("basic: '80%' -> '70%'", text)
        self.assertIn("BV PDF: the printed page changed", text)
        self.assertIn("the PDF is gone", text)
        self.assertIn("new, no saved result yet", text)
        self.check(after, accept=True)
        self.assertTrue(self.check(after)[0])
        with open(os.path.join(self.folder, check.SAVED), encoding="utf-8") as handle:
            self.assertEqual(json.load(handle), after)

    def test_no_samples_or_a_bad_folder_fails(self):
        self.assertFalse(self.check({})[0])
        self.assertFalse(check.check_samples(samples=os.path.join(self.folder, "no"))[0])
        one = {"DD WI/a.pdf": result()}
        self.check(one, accept=True)
        self.assertFalse(self.check(one, problems=["X: needs a PDFs folder"])[0])


if __name__ == "__main__":
    unittest.main()
