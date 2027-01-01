# PyInstaller: puts each app, Python and Tesseract in one folder per app.
# Builds both apps: dist/ImagenBatch and dist/NHDental.
# TESSERACT_DIR is the Tesseract folder to include.
import glob
import os
import sys

from PyInstaller.utils.hooks import collect_data_files

root = os.path.dirname(SPECPATH)
sys.path.insert(0, root)
from desktop.editions import EDITIONS

tesseract = os.environ["TESSERACT_DIR"]
shared = [
    (os.path.join(root, "desktop", "pages", "*.html"), "desktop/pages"),
    (os.path.join(tesseract, "tessdata", "eng.traineddata"), "tesseract/tessdata"),
    (os.path.join(tesseract, "tessdata", "osd.traineddata"), "tesseract/tessdata"),
    (os.path.join(tesseract, "tessdata", "configs"), "tesseract/tessdata/configs"),
    # As data, so PyInstaller keeps the program and its libraries together.
    (os.path.join(tesseract, "tesseract.exe"), "tesseract"),
]
shared += [(path, "tesseract") for path in glob.glob(os.path.join(tesseract, "*.dll"))]
shared += collect_data_files("pdfminer") + collect_data_files("reportlab")

for edition in EDITIONS:
    a = Analysis(
        [os.path.join(root, "desktop", edition.script)],
        pathex=[root],
        # Only its own carriers, so one app never offers those of the other.
        datas=shared + [
            (os.path.join(root, edition.mappings, "*.json"), edition.mappings),
            (os.path.join(root, "desktop", edition.version_file), "desktop"),
        ],
        hiddenimports=[
            "desktop.app", "desktop.checks", "desktop.server", "desktop.session",
            "imagen_batch", "imagen_row_form",
        ],
        excludes=["tkinter", "pandas", "matplotlib"],
    )
    exe = EXE(
        PYZ(a.pure), a.scripts, exclude_binaries=True, name=edition.key, console=False, upx=False
    )
    COLLECT(exe, a.binaries, a.datas, name=edition.key, upx=False)
