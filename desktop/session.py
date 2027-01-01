"""The batch the user is working on, and its copy on this computer.

The copy (batch.json) holds patient details. It exists only so that a batch can
continue after the app was closed, and is deleted when every patient is
complete and exported or the user closes the batch. No log is written.
"""

import dataclasses
import json
import os
import threading

import imagen_batch as engine
from desktop.editions import IMAGEN
from desktop.missing_excel import in_dropbox, write_missing_excel
from imagen_batch import BatchError

UNREAD = (engine.MATCHED, engine.MISSING_PDF, engine.NEEDS_CHOICE)


def app_folder(edition=IMAGEN):
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~/Library/Application Support")
    return os.path.join(base, edition.key)


def _read_json(path):
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _write_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    # Written beside it and swapped, so a crash never leaves half a file.
    with open(path + ".new", "w", encoding="utf-8") as handle:
        json.dump(data, handle)
    os.replace(path + ".new", path)


class Session:
    DETAILS = ("source", "network", "verified_by", "date_verified", "excel", "pdfs")

    def __init__(self, folder=None):
        folder = folder or app_folder()
        self.batch_file = os.path.join(folder, "batch.json")
        self.settings_file = os.path.join(folder, "settings.json")
        self.settings = _read_json(self.settings_file)
        self.lock = threading.RLock()
        self.worker = None
        self._clear()

    def _clear(self):
        self.rows, self.unused, self.problem = [], [], ""
        self.done = self.total = 0
        self.stopping = False
        for name in self.DETAILS:
            setattr(self, name, "")

    # --- Copy on disk ---

    def _save(self):
        with self.lock:
            if self.rows and not self.finished():
                _write_json(self.batch_file, {
                    **{name: getattr(self, name) for name in self.DETAILS},
                    "unused": self.unused,
                    "rows": [dataclasses.asdict(row) for row in self.rows],
                })
            else:
                self._delete_copy()

    def _delete_copy(self):
        for path in (self.batch_file, self.batch_file + ".new"):
            if os.path.exists(path):
                os.remove(path)

    def saved(self):
        """What the start screen says about a batch that was not finished."""
        data = _read_json(self.batch_file)
        try:
            return {
                "carrier": engine.carrier_name(data["source"]),
                "patients": len(data["rows"]),
                "excel": os.path.basename(data["excel"]),
            }
        except (KeyError, TypeError):
            return None

    def resume(self):
        data = _read_json(self.batch_file)
        try:
            rows = [engine.BatchRow(**row) for row in data["rows"]]
            details = {name: data[name] for name in self.DETAILS}
        except (KeyError, TypeError):
            raise BatchError("The saved batch cannot be opened. Start a new one.")
        with self.lock:
            self._clear()
            self.rows, self.unused = rows, data.get("unused", [])
            for name, value in details.items():
                setattr(self, name, value)

    def remember(self, **settings):
        self.settings.update(settings)
        _write_json(self.settings_file, self.settings)

    # --- Steps ---

    def finished(self):
        return bool(self.rows) and all(row.exported and not row.incomplete for row in self.rows)

    def busy(self):
        return bool(self.worker and self.worker.is_alive())

    def _not_busy(self):
        if self.busy():
            raise BatchError("Wait until the PDFs are read, or press Stop.")

    def _verifier(self):
        return engine.share_verifiers(self.verified_by, self.rows)

    def start(self, source, network, verified_by, date_verified, excel, pdfs):
        self._not_busy()
        network = engine.network_label(source, network)
        verified_by = ", ".join(engine.verifier_names(verified_by))
        if not verified_by:
            raise BatchError("Fill in Verified By.")
        date_verified = engine.form._format_mmddyyyy(date_verified)
        if not date_verified:
            raise BatchError("Fill in Date Verified.")
        if not excel:
            raise BatchError("Choose the allocation Excel.")
        if not pdfs:
            raise BatchError("Choose the folder with the PDFs.")
        rows = engine.read_allocation(excel)
        unused = engine.match_pdfs(rows, pdfs, source)
        with self.lock:
            self._clear()
            self.rows, self.unused = rows, unused
            self.source, self.network, self.verified_by = source, network, verified_by
            self.date_verified, self.excel, self.pdfs = date_verified, excel, pdfs
            self._save()
        self.remember(verified_by=verified_by)

    def close(self):
        """Forget the batch. The Excel, the PDFs and the exports stay."""
        self._not_busy()
        with self.lock:
            self._clear()
            self._delete_copy()

    def row(self, row_id):
        for row in self.rows:
            if row.row_id == row_id:
                return row
        raise BatchError("This patient is not in the batch.")

    def look_again(self):
        """Match PDFs that were added to the folder later. Patients who already
        have a PDF keep it."""
        self._not_busy()
        fresh = [dataclasses.replace(row) for row in self.rows]
        self.unused = engine.match_pdfs(fresh, self.pdfs, self.source)
        for row, new in zip(self.rows, fresh):
            if row.status in (engine.MISSING_PDF, engine.NEEDS_CHOICE):
                row.status, row.message = new.status, new.message
                row.pdf_path, row.candidates = new.pdf_path, new.candidates
        taken = {os.path.basename(row.pdf_path) for row in self.rows if row.pdf_path}
        self.unused = [name for name in self.unused if name not in taken]
        self._save()

    def choose_pdf(self, row_id, path):
        self._not_busy()
        row = self.row(row_id)
        if row.status not in UNREAD + (engine.FAILED,):
            raise BatchError("The PDF of this patient was already read.")
        if not str(path).lower().endswith(".pdf"):
            raise BatchError("Choose a PDF.")
        engine.choose_pdf(row, path)
        self.unused = [name for name in self.unused if name != os.path.basename(path)]
        self._save()

    def fill_by_hand(self, row_id):
        self._not_busy()
        engine.fill_by_hand(self.row(row_id), self.source, self._verifier(), self.date_verified)
        self._save()

    def process(self):
        """Read the PDFs in the background; the screen asks for the progress."""
        self._not_busy()
        todo = [row for row in self.rows if row.status in (engine.MATCHED, engine.FAILED)]
        if not todo:
            raise BatchError("There are no PDFs to read.")
        self.done, self.total, self.stopping, self.problem = 0, len(todo), False, ""

        def progress(_row, done, _total):
            self.done = done
            self._save()

        def work():
            try:
                engine.read_batch(
                    todo, self.source, self.network, self._verifier(), self.date_verified,
                    on_progress=progress, cancelled=lambda: self.stopping,
                )
            except Exception as error:
                self.problem = f"Reading stopped ({type(error).__name__}). Press Process again."

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def stop(self):
        self.stopping = True

    def save_row(self, row_id, values, read_again=False):
        """Save the form of one patient. Returns True when the PDF must be read
        again first, because In or Out changed for Guardian or Principal."""
        row = self.row(row_id)
        if not row.values:
            raise BatchError("The PDF of this patient is not read yet.")
        form = engine.form
        form.normalize_network_status(values, self.source)
        old = form.network_choice(row.values.get("provider_network_status"))
        new = form.network_choice(values.get("provider_network_status"))
        if form.mapped_source_needs_network(self.source) and new and new != old:
            if not read_again:
                return True
            self._not_busy()
            row.status = engine.MATCHED
            engine.read_batch([row], self.source, new, self._verifier(), self.date_verified)
        else:
            engine.save_values(row, self.source, values)
        self._save()
        return False

    def export(self, out_folder):
        self._not_busy()
        ready = [row for row in self.rows if row.status == engine.READY and not row.exported]
        if not ready:
            raise BatchError("No patient is ready to export.")
        problems = engine.export_batch(self.rows, self.source, out_folder)
        for row, problem in problems:
            row.message = problem
        saved = [row for row in ready if row.exported]
        for row in saved:
            row.message = ""
        self.remember(out_folder=out_folder)
        self._save()
        return {
            "saved": len(saved),
            "problems": len(problems),
            "folder": os.path.dirname(saved[0].exported[0]) if saved else "",
        }

    def export_missing(self, out_folder):
        """Export every patient who was read, also with empty fields, and save
        the missing data Excel beside the PDFs."""
        self._not_busy()
        read = [row for row in self.rows if row.status in (engine.READY, engine.NEEDS_FIELDS)]
        if not read:
            raise BatchError("No patient is read yet. Press Process first.")
        problems = engine.export_batch(self.rows, self.source, out_folder, incomplete=True)
        for row in read:
            row.message = ""
        for row, problem in problems:
            row.message = problem
        self.remember(out_folder=out_folder)
        self._save()
        path = write_missing_excel(
            self.rows, self.excel, engine.export_folder(self.source, out_folder)
        )
        exported = [row for row in self.rows if row.exported]
        return {
            "file": path,
            "missing": sum(row.incomplete for row in exported),
            "without_pdf": len(self.rows) - len(exported),
            "problems": len(problems),
            "dropbox": in_dropbox(path),
        }

    # --- For the screen ---

    def state(self):
        return {
            "carrier": engine.carrier_name(self.source) if self.source else "",
            "network": self.network,
            "excel": os.path.basename(self.excel),
            "pdfs": self.pdfs,
            "out_folder": self.settings.get("out_folder", ""),
            "busy": self.busy(),
            "stopping": self.stopping and self.busy(),
            "done": self.done,
            "total": self.total,
            "problem": self.problem,
            "unused": self.unused,
            "shared": len(engine.verifier_names(self.verified_by)) > 1,
            "rows": [self._row_state(row) for row in self.rows],
        }

    @staticmethod
    def _row_state(row):
        return {
            "id": row.row_id,
            "patient": row.patient or "(no name)",
            "dob": row.link_values.get("patient_dob", ""),
            "patient_id": row.link_values.get("pms_patient_id", ""),
            "where": row.where,
            "pdf": os.path.basename(row.pdf_path),
            "candidates": [os.path.basename(path) for path in row.candidates],
            "status": (
                row.status if not row.exported
                else "Exported, IBV" if row.incomplete else "Exported"
            ),
            "message": row.message,
            "missing": row.missing,
            "warnings": row.warnings,
            "verified_by": row.values.get("verified_by") or "",
        }
