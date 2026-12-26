"""The desktop app must not drift away from the web app."""

import os
import re
import subprocess
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)


def pins(name):
    with open(os.path.join(ROOT, name), encoding="utf-8") as handle:
        return dict(re.findall(r"^([\w-]+)==(\S+)", handle.read(), re.MULTILINE))


class DesktopTest(unittest.TestCase):
    def test_same_package_versions_as_the_web_app(self):
        web, desktop = pins("requirements.txt"), pins("desktop/requirements.txt")
        shared = set(web) & set(desktop)
        self.assertGreaterEqual(
            shared, {"Flask", "openpyxl", "numpy", "pdfplumber", "reportlab", "pytesseract"}
        )
        self.assertEqual({k: web[k] for k in shared}, {k: desktop[k] for k in shared})

    def test_web_app_does_not_load_the_desktop_app(self):
        code = (
            "import sys, excel_comparison;"
            "print([m for m in sys.modules if m.split('.')[0] in "
            "('desktop', 'imagen_batch', 'webview')])"
        )
        out = subprocess.run(
            [sys.executable, "-c", code], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout
        self.assertEqual(out.strip().splitlines()[-1], "[]")


if __name__ == "__main__":
    unittest.main()
