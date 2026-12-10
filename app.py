import io
import os
import secrets
import shutil
import tempfile
from pathlib import Path
from threading import Lock
from time import time

from flask import Flask, abort, redirect, render_template, request, send_file, url_for

from main import analyze_workbook, save_advice_report
from storage import (
    cleanup_report_sessions,
    database_enabled,
    delete_report_session,
    load_report_session,
    save_report_session,
)


app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

_sessions = {}
_sessions_lock = Lock()
_session_dir = Path(tempfile.gettempdir()) / "excel-sorteren-web"
_session_dir.mkdir(parents=True, exist_ok=True)


@app.get("/health")
def health():
    return {"status": "ok"}


def _cleanup_sessions():
    cutoff = time() - 6 * 60 * 60
    with _sessions_lock:
        expired = [
            session_id
            for session_id, session in _sessions.items()
            if session["created"] < cutoff
        ]
        for session_id in expired:
            session_dir = _session_dir / session_id
            if session_dir.exists():
                shutil.rmtree(session_dir)
            _sessions.pop(session_id, None)
    if database_enabled():
        cleanup_report_sessions()


def _get_session(session_id):
    _cleanup_sessions()
    with _sessions_lock:
        session = _sessions.get(session_id)
    if session is not None:
        return session

    session = load_report_session(session_id)
    if session is None:
        return None

    # Materialize the stored workbook only when a report is requested.
    session_dir = _session_dir / session_id
    session_dir.mkdir(parents=True, exist_ok=True)
    suffix = Path(session["filename"]).suffix.casefold()
    source_path = session_dir / f"bronbestand{suffix}"
    source_path.write_bytes(session.pop("source_data"))
    session["source"] = str(source_path)
    return session


@app.get("/")
def index():
    return render_template("index.html")


@app.post("/analyze")
def analyze():
    uploaded = request.files.get("file")
    if uploaded is None or not uploaded.filename:
        return render_template(
            "index.html",
            error="Kies eerst een Excel-bestand.",
        ), 400

    suffix = Path(uploaded.filename).suffix.casefold()
    if suffix not in {".xlsx", ".xlsm"}:
        return render_template(
            "index.html",
            error="Alleen .xlsx- en .xlsm-bestanden worden ondersteund.",
        ), 400

    _cleanup_sessions()
    session_id = secrets.token_urlsafe(16)
    session_dir = _session_dir / session_id
    session_dir.mkdir(parents=True)
    source_path = session_dir / f"bronbestand{suffix}"
    uploaded.save(source_path)

    try:
        findings, summary = analyze_workbook(source_path)
    except Exception as exc:
        shutil.rmtree(session_dir)
        return render_template(
            "index.html",
            error=f"Het bestand kon niet worden gecontroleerd: {exc}",
        ), 400

    session = {
        "created": time(),
        "source": str(source_path),
        "filename": uploaded.filename,
        "findings": findings,
        "summary": summary,
    }

    if database_enabled():
        try:
            save_report_session(
                session_id,
                uploaded.filename,
                source_path.read_bytes(),
                findings,
                summary,
            )
            # PostgreSQL now owns the session; no worker-local state is needed.
            shutil.rmtree(session_dir)
        except Exception:
            shutil.rmtree(session_dir, ignore_errors=True)
            app.logger.exception("Opslaan van analysesessie in PostgreSQL is mislukt")
            return render_template(
                "index.html",
                error="De resultaten konden niet veilig worden opgeslagen. Probeer het opnieuw.",
            ), 503
    else:
        with _sessions_lock:
            _sessions[session_id] = session

    return render_template(
        "results.html",
        session_id=session_id,
        filename=uploaded.filename,
        findings=findings,
        summary=summary,
    )


@app.get("/report/<session_id>")
def download_report(session_id):
    session = _get_session(session_id)
    if session is None:
        abort(404)

    source_path = Path(session["source"])
    output = io.BytesIO()
    output_path = source_path.parent / "adviesrapport.xlsx"
    try:
        save_advice_report(
            output_path,
            source_path,
            session["findings"],
            session["summary"],
        )
        output.write(output_path.read_bytes())
    except Exception as exc:
        abort(500, description=f"Het rapport kon niet worden gemaakt: {exc}")
    finally:
        if output_path.exists():
            output_path.unlink()

    output.seek(0)
    stem = Path(session["filename"]).stem
    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"{stem}_adviesrapport.xlsx",
    )


@app.post("/clear/<session_id>")
def clear_session(session_id):
    session = _get_session(session_id)
    if session is not None:
        if session.get("source"):
            session_dir = Path(session["source"]).parent
            if session_dir.exists():
                shutil.rmtree(session_dir)
        with _sessions_lock:
            _sessions.pop(session_id, None)
        if database_enabled():
            delete_report_session(session_id)
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.getenv("PORT", "5000")),
        debug=False,
    )
