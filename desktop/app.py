"""Imagen Batch desktop app.

Step 2 of specs/2026-12-26-desktop-batch-app: one window that checks whether
the app works on this computer. The batch screens come in step 3.

    ImagenBatch.exe                        the window
    ImagenBatch.exe --self-test out.json   the same checks without a window
"""

import json
import multiprocessing
import os
import sys

FROZEN = getattr(sys, "frozen", False)
ROOT = (
    sys._MEIPASS if FROZEN else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
)

PAGE = """<!doctype html><html><head><meta charset="utf-8"><title>Imagen Batch</title><style>
body{font:16px "Segoe UI",system-ui,sans-serif;margin:0;padding:32px;color:#1f2937;background:#fff}
h1{font-size:24px;margin:0 0 4px}p{color:#4b5563;margin:0 0 20px}
li{padding:12px 0;border-bottom:1px solid #e5e7eb;list-style:none}ul{padding:0;margin:0 0 20px}
small{display:block;color:#4b5563}.ok{color:#15803d}.bad{color:#b91c1c}#end{font-weight:600}
</style></head><body><h1>Imagen Batch</h1><p>Version __VERSION__. This test version checks that
the app works on this computer. It uses made-up data.</p><ul id="list"></ul>
<div id="end" role="status">Checking, this can take a minute...</div><script>
window.addEventListener('pywebviewready', async function () {
  const end = document.getElementById('end');
  try {
    const results = await window.pywebview.api.run_checks();
    results.forEach(function (r) {
      const li = document.createElement('li'), mark = document.createElement('b'),
        more = document.createElement('small');
      mark.className = r.passed ? 'ok' : 'bad';
      mark.textContent = r.passed ? 'OK  ' : 'Failed  ';
      more.textContent = r.detail + ' (' + r.seconds + ' seconds)';
      li.append(mark, r.title, more);
      document.getElementById('list').append(li);
    });
    const good = results.every(function (r) { return r.passed; });
    end.className = good ? 'ok' : 'bad';
    end.textContent = good ? 'Everything works on this computer.'
      : 'Something does not work. Please send a screenshot of this window.';
  } catch (error) { end.className = 'bad'; end.textContent = 'The checks stopped: ' + error; }
});</script></body></html>"""


def use_bundled_ocr():
    """The installer brings its own Tesseract; nothing to install by hand."""
    folder = os.path.join(ROOT, "tesseract")
    if os.path.isdir(folder):
        # Processes that read PDFs inherit these.
        os.environ["PATH"] = folder + os.pathsep + os.environ.get("PATH", "")
        os.environ["TESSDATA_PREFIX"] = os.path.join(folder, "tessdata")


def version():
    with open(os.path.join(ROOT, "desktop", "VERSION"), encoding="utf-8") as handle:
        return handle.read().strip()


class Api:
    """What the page can call."""

    def run_checks(self):
        from desktop.checks import run_checks

        return run_checks()


def main():
    use_bundled_ocr()
    if len(sys.argv) == 3 and sys.argv[1] == "--self-test":
        results = Api().run_checks()
        with open(sys.argv[2], "w", encoding="utf-8") as handle:
            json.dump({"version": version(), "results": results}, handle, indent=1)
        return 0 if all(result["passed"] for result in results) else 1
    import webview

    webview.create_window(
        "Imagen Batch", html=PAGE.replace("__VERSION__", version()), js_api=Api(),
        width=720, height=620,
    )
    webview.start()
    return 0


if __name__ == "__main__":
    multiprocessing.freeze_support()  # must be first: reading processes start here too
    if not FROZEN:
        sys.path.insert(0, ROOT)
    sys.exit(main())
