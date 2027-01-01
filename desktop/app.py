"""Imagen Batch desktop app: the window around the screens in server.py.
NH Dental (nh_app.py) is the same app with other carriers; see editions.py.

    ImagenBatch.exe                        the app
    ImagenBatch.exe --self-test out.json   checks this computer, without a window

Spec: specs/2026-12-26-desktop-batch-app.
"""

import json
import multiprocessing
import os
import sys

FROZEN = getattr(sys, "frozen", False)
ROOT = (
    sys._MEIPASS if FROZEN else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
)

if not FROZEN and ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from desktop.editions import IMAGEN  # noqa: E402


def use_bundled_ocr():
    """The installer brings its own Tesseract; nothing to install by hand."""
    folder = os.path.join(ROOT, "tesseract")
    if os.path.isdir(folder):
        # Processes that read PDFs inherit these.
        os.environ["PATH"] = folder + os.pathsep + os.environ.get("PATH", "")
        os.environ["TESSDATA_PREFIX"] = os.path.join(folder, "tessdata")


def version(edition=IMAGEN):
    with open(os.path.join(ROOT, "desktop", edition.version_file), encoding="utf-8") as handle:
        return handle.read().strip()


def only_one(folder):
    """Two open apps would overwrite each other's batch. Returns the lock, or
    None when the app is already open."""
    os.makedirs(folder, exist_ok=True)
    handle = open(os.path.join(folder, "open.lock"), "a+")
    try:
        if sys.platform == "win32":
            import msvcrt

            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        handle.close()
        return None
    return handle


def file_dialog(window, kind):
    import webview

    if kind in ("pdfs", "out"):
        chosen = window.create_file_dialog(webview.FileDialog.FOLDER)
    else:
        kinds = {"excel": "Excel (*.xlsx;*.xlsm)", "pdf": "PDF (*.pdf)"}
        chosen = window.create_file_dialog(webview.FileDialog.OPEN, file_types=(kinds[kind],))
    if not chosen:
        return ""
    return chosen if isinstance(chosen, str) else chosen[0]


def self_test(report, edition=IMAGEN):
    from desktop.checks import run_checks

    results = run_checks(edition)
    with open(report, "w", encoding="utf-8") as handle:
        json.dump({"version": version(edition), "results": results}, handle, indent=1)
    return 0 if all(result["passed"] for result in results) else 1


def main(edition=IMAGEN):
    use_bundled_ocr()
    if len(sys.argv) == 3 and sys.argv[1] == "--self-test":
        return self_test(sys.argv[2], edition)
    import webview

    from desktop.server import create_app, serve
    from desktop.session import Session, app_folder

    lock = only_one(app_folder(edition))
    if lock is None:
        webview.create_window(
            edition.name, html="<p style='font:16px sans-serif;margin:32px'>" + edition.name +
            " is already open. Close this window and use the other one.</p>", width=460, height=180,
        )
        webview.start()
        return 0
    windows = []
    app = create_app(
        Session(app_folder(edition)), lambda kind: file_dialog(windows[0], kind),
        version(edition), edition=edition,
    )
    windows.append(webview.create_window(
        edition.name, serve(app), width=1240, height=820, min_size=(900, 600), text_select=True,
    ))
    webview.start()
    # Closed. PDFs still being read are dropped; the batch can continue later.
    for process in multiprocessing.active_children():
        process.terminate()
    os._exit(0)


if __name__ == "__main__":
    multiprocessing.freeze_support()  # must be first: reading processes start here too
    sys.exit(main())
