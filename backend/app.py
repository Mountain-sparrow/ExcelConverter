from __future__ import annotations

from datetime import datetime
from pathlib import Path
from uuid import uuid4

from flask import Flask, jsonify, request, send_file, send_from_directory
from werkzeug.utils import secure_filename

from .converter import ConversionError, DocumentConverter
from .exporter import WorkbookExporter
from .session_store import FileSessionStore


BASE_DIR = Path(__file__).resolve().parents[1]
WEB_DIR = BASE_DIR / "web"
RUNTIME_DIR = BASE_DIR / "runtime"
UPLOAD_DIR = RUNTIME_DIR / "uploads"
EXPORT_DIR = RUNTIME_DIR / "exports"
SESSION_DIR = RUNTIME_DIR / "sessions"


def create_app() -> Flask:
    app = Flask(__name__, static_folder=str(WEB_DIR), static_url_path="")
    app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

    converter = DocumentConverter()
    exporter = WorkbookExporter(EXPORT_DIR)
    sessions = FileSessionStore(SESSION_DIR)

    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    SESSION_DIR.mkdir(parents=True, exist_ok=True)

    @app.get("/api/health")
    def health() -> tuple[dict[str, object], int]:
        return (
            {
                "status": "ok",
                "ocr_available": converter.ocr_available,
                "upload_limit_mb": 25,
            },
            200,
        )

    @app.post("/api/upload")
    def upload() -> tuple[object, int]:
        uploaded = request.files.get("file")
        if uploaded is None or not uploaded.filename:
            return jsonify({"detail": "Select a file to convert."}), 400

        session_id = uuid4().hex
        safe_name = secure_filename(uploaded.filename) or f"upload-{session_id}"
        save_path = UPLOAD_DIR / f"{session_id}-{safe_name}"
        uploaded.save(save_path)

        try:
            session_payload = converter.convert(save_path, uploaded.filename)
        except ConversionError as exc:
            if save_path.exists():
                save_path.unlink()
            return jsonify({"detail": str(exc)}), 400

        session_payload.update(
            {
                "session_id": session_id,
                "created_at": datetime.now().isoformat(timespec="seconds"),
                "file_path": str(save_path),
            }
        )
        sessions.save(session_payload)
        return jsonify(session_payload), 200

    @app.get("/api/session/<session_id>")
    def get_session(session_id: str) -> tuple[object, int]:
        try:
            return jsonify(sessions.load(session_id)), 200
        except KeyError:
            return jsonify({"detail": "Session not found."}), 404

    @app.put("/api/session/<session_id>")
    def update_session(session_id: str) -> tuple[object, int]:
        payload = request.get_json(silent=True) or {}
        try:
            existing = sessions.load(session_id)
        except KeyError:
            return jsonify({"detail": "Session not found."}), 404

        existing["sheets"] = payload.get("sheets", existing.get("sheets", []))
        for sheet in existing["sheets"]:
            sheet["row_count"] = len(sheet.get("rows", []))
            sheet["column_count"] = len(sheet.get("headers", []))
        existing["notes"] = payload.get("notes", existing.get("notes", []))
        existing["updated_at"] = datetime.now().isoformat(timespec="seconds")
        sessions.save(existing)
        return jsonify(existing), 200

    @app.post("/api/export/<session_id>")
    def export_session(session_id: str):  # type: ignore[no-untyped-def]
        payload = request.get_json(silent=True) or {}
        try:
            session = sessions.load(session_id)
        except KeyError:
            return jsonify({"detail": "Session not found."}), 404

        if payload.get("sheets"):
            session["sheets"] = payload["sheets"]
            for sheet in session["sheets"]:
                sheet["row_count"] = len(sheet.get("rows", []))
                sheet["column_count"] = len(sheet.get("headers", []))
            session["updated_at"] = datetime.now().isoformat(timespec="seconds")
            sessions.save(session)

        output_path = exporter.export(session)
        return send_file(
            output_path,
            as_attachment=True,
            download_name=output_path.name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    @app.delete("/api/session/<session_id>")
    def delete_session(session_id: str) -> tuple[object, int]:
        try:
            payload = sessions.load(session_id)
        except KeyError:
            return jsonify({"detail": "Session not found."}), 404

        sessions.delete(session_id)
        file_path = Path(payload.get("file_path", ""))
        if file_path.exists():
            file_path.unlink()
        return jsonify({"deleted": True}), 200

    @app.get("/")
    def index():  # type: ignore[no-untyped-def]
        return send_from_directory(WEB_DIR, "index.html")

    @app.get("/<path:asset_path>")
    def static_files(asset_path: str):  # type: ignore[no-untyped-def]
        candidate = WEB_DIR / asset_path
        if candidate.exists() and candidate.is_file():
            return send_from_directory(WEB_DIR, asset_path)
        return send_from_directory(WEB_DIR, "index.html")

    return app
