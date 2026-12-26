# PyInstaller: puts the app, Python and Tesseract in one folder.
# TESSERACT_DIR is the Tesseract folder to include.
import glob
import os

from PyInstaller.utils.hooks import collect_data_files

root = os.path.dirname(SPECPATH)
tesseract = os.environ["TESSERACT_DIR"]
datas = [
    (os.path.join(root, "imagen_mappings", "*.json"), "imagen_mappings"),
    (os.path.join(root, "desktop", "VERSION"), "desktop"),
    (os.path.join(root, "desktop", "pages", "*.html"), "desktop/pages"),
    (os.path.join(tesseract, "tessdata", "eng.traineddata"), "tesseract/tessdata"),
    (os.path.join(tesseract, "tessdata", "osd.traineddata"), "tesseract/tessdata"),
    (os.path.join(tesseract, "tessdata", "configs"), "tesseract/tessdata/configs"),
    # As data, so PyInstaller keeps the program and its libraries together.
    (os.path.join(tesseract, "tesseract.exe"), "tesseract"),
]
datas += [(path, "tesseract") for path in glob.glob(os.path.join(tesseract, "*.dll"))]
datas += collect_data_files("pdfminer") + collect_data_files("reportlab")

a = Analysis(
    [os.path.join(root, "desktop", "app.py")],
    pathex=[root],
    datas=datas,
    hiddenimports=["desktop.checks", "desktop.server", "desktop.session", "imagen_batch", "imagen_row_form"],
    excludes=["tkinter", "pandas", "matplotlib"],
)
exe = EXE(
    PYZ(a.pure), a.scripts, exclude_binaries=True, name="ImagenBatch", console=False, upx=False
)
COLLECT(exe, a.binaries, a.datas, name="ImagenBatch", upx=False)
