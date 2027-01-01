"""Check the desktop app on this computer before a Windows build.

    ./desktop.sh check     tests, self-test, and sample PDFs against saved results
    ./desktop.sh accept    save the current sample results as the correct ones

Samples: ~/Downloads/Imagen batch sample/<carrier>/ with an allocation Excel and
a PDFs folder, or the folder in IMAGEN_SAMPLES. NH carriers have their own
folder, such as "NH DD INS". The saved results hold patient
details, so they stay beside the samples and never go in this public repository.
"""

import glob
import io
import json
import os
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import imagen_batch as engine  # noqa: E402
import imagen_row_form as form  # noqa: E402
from desktop.editions import EDITIONS  # noqa: E402

SAMPLES = os.path.expanduser(
    os.environ.get("IMAGEN_SAMPLES") or "~/Downloads/Imagen batch sample"
)
SAVED = "saved-results.json"
DATE = "01/02/2026"  # fixed, so that results do not change every day


def source_of(folder_name):
    """Carrier key of a sample folder: "DD Toolkit" -> "dd_toolkit",
    "NH DD INS" -> "nh_dd_ins"."""
    wanted = folder_name.strip().lower()
    for source, label in engine.carrier_choices():
        names = [source, source.replace("_", " ")]
        if not source.startswith(form.NH_SOURCE_PREFIX):
            names.append(label.lower())  # NH and Imagen can have the same label
        if wanted in names:
            return source
    return ""


def sample_rows(samples):
    """([(carrier folder, source, row)], [problem]) of every sample PDF."""
    found, problems = [], []
    for folder in sorted(glob.glob(os.path.join(samples, "*", ""))):
        name = os.path.basename(os.path.dirname(folder))
        source, pdfs = source_of(name), os.path.join(folder, "PDFs")
        excels = [
            path for path in glob.glob(os.path.join(folder, "*.xlsx"))
            if not os.path.basename(path).startswith("~$")
        ]
        if not source or not os.path.isdir(pdfs) or len(excels) != 1:
            problems.append(f"{name}: needs a known carrier, one Excel and a PDFs folder")
            continue
        rows = engine.read_allocation(excels[0])
        unused = engine.match_pdfs(rows, pdfs, source)
        found += [(name, source, row) for row in rows if row.status == engine.MATCHED]
        # A PDF that is not in the Excel is still worth reading.
        for number, pdf in enumerate(unused, 1):
            patient = form.patient_from_upload(pdf, "", "")["name"]
            found.append((name, source, engine.BatchRow(
                -number, "", {"patient_name": patient}, engine.MATCHED,
                pdf_path=os.path.join(pdfs, pdf),
            )))
    return found, problems


def printed_lines(row, source, variant):
    import pdfplumber

    data = form.build_output_pdf_bytes(row.values, variant=variant, source=source)
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        return [line for page in pdf.pages for line in (page.extract_text() or "").splitlines()]


def read_samples(samples):
    """({"<carrier>/<file>": result}, [problem])"""
    rows, problems = sample_rows(samples)
    results = {}
    if not rows:
        return results, problems
    with engine._pool(min(6, engine.default_workers() + 2, len(rows))) as pool:
        jobs = {}
        for name, source, row in rows:
            network = "In-Network" if form.mapped_source_needs_network(source) else ""
            job = pool.submit(
                engine.read_patient_pdf, row.pdf_path, source, row.link_values, network
            )
            jobs[job] = (name, source, row)
        for job in as_completed(jobs):
            name, source, row = jobs[job]
            engine._apply_result(row, source, job.result(), "Test", DATE)
            results[f"{name}/{os.path.basename(row.pdf_path)}"] = {
                "status": row.status,
                "message": row.message,
                "warnings": row.warnings,
                "empty BV fields": row.missing_bv,
                "empty EV fields": row.missing_ev,
                "values": {k: v for k, v in row.values.items() if not k.startswith("_")},
                "BV PDF": printed_lines(row, source, "bv") if row.values else [],
                "EV PDF": printed_lines(row, source, "ev") if row.values else [],
            }
    return results, problems


def differences(saved, now):
    """Lines that say what changed between two results of one PDF."""
    lines = []
    for part in now:
        old, new = saved.get(part), now[part]
        if old == new:
            continue
        if part == "values":
            old = old or {}
            lines += [
                f"{key}: {old.get(key, '')!r} -> {new.get(key, '')!r}"
                for key in sorted(set(old) | set(new)) if old.get(key, "") != new.get(key, "")
            ]
        elif part.endswith(" PDF"):
            lines.append(f"{part}: the printed page changed")
        else:
            lines.append(f"{part}: {old!r} -> {new!r}")
    return lines


def check_samples(accept=False, samples=SAMPLES):
    """(passed, [line])"""
    if not os.path.isdir(samples):
        return False, [f"No sample folder: {samples}"]
    now, lines = read_samples(samples)
    passed = bool(now) and not lines
    path = os.path.join(samples, SAVED)
    saved = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8") as handle:
            saved = json.load(handle)
    changed = 0
    for name in sorted(set(saved) | set(now)):
        if name not in now:
            found = ["the PDF is gone"]
        elif name not in saved:
            found = ["new, no saved result yet"]
        else:
            found = differences(saved[name], now[name])
        if found:
            changed += 1
            lines.append(name)
            lines += [f"    {line}" for line in found]
    if accept:
        with open(path + ".new", "w", encoding="utf-8") as handle:
            json.dump(now, handle, indent=1, sort_keys=True)
        os.replace(path + ".new", path)
        return passed, lines + [f"Saved the results of {len(now)} PDFs in {path}"]
    lines.append(f"{len(now)} PDFs, {changed} changed")
    read = {source_of(name.split("/")[0]) for name in now}
    without = [
        f"NH {label}" if source.startswith(form.NH_SOURCE_PREFIX) else label
        for source, label in engine.carrier_choices() if source not in read
    ]
    if without:
        lines.append("Not checked, no sample PDF: " + ", ".join(without))
    if changed:
        lines.append("If these changes are right, run: ./desktop.sh accept")
    return passed and not changed, lines


def run(command):
    env = dict(os.environ, PYTHONUTF8="1")
    return subprocess.run(
        command, cwd=ROOT, env=env, text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT
    )


def check_tests(name):
    result = run([sys.executable, "-m", "unittest", f"tests.{name}"])
    lines = result.stdout.strip().splitlines()
    return result.returncode == 0, lines[-1:] if result.returncode == 0 else lines[-40:]


def check_self_test(script):
    """The check that the installed Windows app also runs."""
    with tempfile.TemporaryDirectory() as folder:
        report = os.path.join(folder, "report.json")
        result = run([sys.executable, os.path.join("desktop", script), "--self-test", report])
        if not os.path.exists(report):
            return False, result.stdout.strip().splitlines()[-20:]
        with open(report, encoding="utf-8") as handle:
            items = json.load(handle)["results"]
    return result.returncode == 0, [
        f"{'ok  ' if item['passed'] else 'FAIL'} {item['title']}: {item['detail']}"
        for item in items
    ]


def main():
    if sys.argv[1:] == ["accept"]:
        passed, lines = check_samples(accept=True)
        print("\n".join(lines))
        return 0 if passed else 1
    started = time.monotonic()
    jobs = {
        f"Tests: {os.path.basename(path)[:-3]}": (check_tests, os.path.basename(path)[:-3])
        for path in sorted(glob.glob(os.path.join(ROOT, "tests", "test_*.py")))
    }
    for edition in EDITIONS:
        jobs[f"App self-test: {edition.name}"] = (check_self_test, edition.script)
    jobs["Sample PDFs"] = (check_samples,)
    failed = []
    with ThreadPoolExecutor(len(jobs)) as pool:
        running = {pool.submit(*job): title for title, job in jobs.items()}
        for done in as_completed(running):
            passed, lines = done.result()
            print(f"\n[{'PASS' if passed else 'FAIL'}] {running[done]}", flush=True)
            for line in lines:
                print(f"    {line}")
            if not passed:
                failed.append(running[done])
    print(f"\n{time.monotonic() - started:.0f} seconds.", end=" ")
    print("FAILED: " + ", ".join(sorted(failed)) if failed else "Everything passed.")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
