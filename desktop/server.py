"""The screens, served only inside this computer.

Every request needs the secret key that the app window gets at the start, so
another program or web page on this computer cannot read patient details.
"""

import hmac
import io
import os
import secrets
import subprocess
import sys
from datetime import date

from flask import (
    Flask, abort, jsonify, redirect, render_template, request, send_file,
)

import imagen_batch as engine
import imagen_row_form as form
from desktop.editions import IMAGEN
from imagen_batch import BatchError


def open_on_computer(path):
    """Open a file or folder in its own program."""
    if sys.platform == "win32":
        os.startfile(path)
    else:
        subprocess.Popen(["open", path])


def create_app(session, pick, version="", opener=open_on_computer, edition=IMAGEN):
    """pick(kind) shows a file dialog: "excel", "pdfs", "pdf" or "out"."""
    app = Flask(__name__, template_folder="pages")
    app.jinja_env.globals["app_name"] = edition.name
    # Two apps on one computer share the address 127.0.0.1, not the cookie.
    cookie = edition.key
    form_page = form.FORM_PAGES[edition.page]
    own_carriers = engine.carrier_choices(form_page)
    app.config["KEY"] = key = secrets.token_urlsafe(32)

    @app.before_request
    def only_this_window():
        if request.host.split(":")[0] != "127.0.0.1":
            abort(403)
        given = request.args.get("key", "")
        if request.path == "/" and given and hmac.compare_digest(given, key):
            response = redirect("/")
            response.set_cookie(cookie, key, httponly=True, samesite="Strict")
            return response
        if not hmac.compare_digest(request.cookies.get(cookie, ""), key):
            abort(403)

    @app.after_request
    def keep_nothing(response):
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.errorhandler(BatchError)
    def problem(error):
        return jsonify({"error": str(error)}), 400

    @app.errorhandler(OSError)
    def disk_problem(error):
        return jsonify({"error": f"This did not work ({type(error).__name__})."}), 500

    def sent():
        return request.get_json(silent=True) or {}

    # --- Start ---

    @app.get("/")
    def start_page():
        if session.rows:
            return redirect("/batch")
        carriers = [
            {"key": source, "label": label, "network": form.mapped_source_needs_network(source)}
            for source, label in own_carriers
        ]
        return render_template(
            "start.html", carriers=sorted(carriers, key=lambda item: item["label"].lower()),
            today=date.today().isoformat(), verified_by=session.settings.get("verified_by", ""),
            saved=session.saved(), version=version,
        )

    @app.post("/pick/<kind>")
    def pick_path(kind):
        if kind not in ("excel", "pdfs", "out"):
            abort(404)
        path = pick(kind)
        if path and kind == "out":
            session.remember(out_folder=path)
        return jsonify({"path": path or ""})

    @app.post("/start")
    def start():
        data = sent()
        if data.get("source") not in dict(own_carriers):
            raise BatchError("Choose a carrier.")
        session.start(**{
            name: data.get(name, "")
            for name in ("source", "network", "verified_by", "date_verified", "excel", "pdfs")
        })
        return jsonify({})

    @app.post("/resume")
    def resume():
        session.resume()
        return jsonify({})

    @app.post("/close")
    def close():
        session.close()
        return jsonify({})

    # --- Batch ---

    @app.get("/batch")
    def batch_page():
        if not session.rows:
            return redirect("/")
        return render_template("batch.html", state=session.state())

    @app.get("/state")
    def state():
        return jsonify(session.state())

    @app.post("/process")
    def process():
        session.process()
        return jsonify(session.state())

    @app.post("/stop")
    def stop():
        session.stop()
        return jsonify(session.state())

    @app.post("/look-again")
    def look_again():
        session.look_again()
        return jsonify(session.state())

    def export_with(work):
        folder = session.settings.get("out_folder", "")
        if not os.path.isdir(folder):
            folder = pick("out")
        if not folder:
            return jsonify({**session.state(), "result": None})
        result = work(folder)
        return jsonify({**session.state(), "result": result})

    @app.post("/export")
    def export():
        return export_with(session.export)

    @app.post("/export-missing")
    def export_missing():
        return export_with(session.export_missing)

    @app.post("/open-export")
    def open_export():
        folders = [os.path.dirname(row.exported[0]) for row in session.rows if row.exported]
        if not folders or not os.path.isdir(folders[-1]):
            raise BatchError("The export folder is not there.")
        opener(folders[-1])
        return jsonify({})

    # --- One patient ---

    @app.post("/rows/<int:row_id>/pdf")
    def choose_pdf(row_id):
        name = sent().get("name")
        if name:
            paths = [
                path for path in session.row(row_id).candidates if os.path.basename(path) == name
            ]
            path = paths[0] if paths else ""
        else:
            path = pick("pdf")
        if path:
            session.choose_pdf(row_id, path)
        return jsonify(session.state())

    @app.post("/rows/<int:row_id>/open")
    def open_pdf(row_id):
        path = session.row(row_id).pdf_path
        if not path or not os.path.isfile(path):
            raise BatchError("The PDF is not there.")
        opener(path)
        return jsonify({})

    @app.post("/rows/<int:row_id>/by-hand")
    def by_hand(row_id):
        session.fill_by_hand(row_id)
        return jsonify({})

    @app.get("/rows/<int:row_id>")
    def row_page(row_id):
        row = session.row(row_id)
        if not row.values:
            return redirect("/batch")
        # The web form as it is, plus a bar with this app's own buttons.
        page = form.render_page(row.values, page=form_page)
        extra = render_template(
            "patient.html", row=row, source=session.source, pdf=os.path.basename(row.pdf_path),
            values={key: row.values.get(key) or "" for key in form.ALL_FORM_FIELD_KEYS},
            manual=row.values.get("_manual_fields") or [],
        )
        before, end, after = page.rpartition("</body>")
        return before + extra + end + after

    def form_values():
        return form.apply_plan_notes_from_form(form.values_from_form(request.form), request.form)

    @app.post("/rows/<int:row_id>/save")
    def save_row(row_id):
        again = session.save_row(
            row_id, form_values(), read_again=request.args.get("read_again") == "1"
        )
        row = session.row(row_id)
        return jsonify({"read_again": again, "status": row.status, "message": row.message})

    @app.post("/rows/<int:row_id>/preview/<variant>")
    def preview(row_id, variant):
        if variant not in ("bv", "ev"):
            abort(404)
        session.row(row_id)
        values = form.normalize_network_status(form_values(), session.source)
        data = form.build_output_pdf_bytes(values, variant=variant, source=session.source)
        return send_file(io.BytesIO(data), mimetype="application/pdf")

    return app


def serve(app):
    """Start on a free port of this computer only. Returns the first URL."""
    import threading

    from werkzeug.serving import WSGIRequestHandler, make_server

    class Quiet(WSGIRequestHandler):
        def log(self, *args, **kwargs):
            pass  # addresses are not worth a log, and there is no console

    server = make_server("127.0.0.1", 0, app, threaded=True, request_handler=Quiet)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return f"http://127.0.0.1:{server.server_port}/?key={app.config['KEY']}"
