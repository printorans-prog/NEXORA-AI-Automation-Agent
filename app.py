"""
NEXORA AI - Flask web app.

Phase 1: /api/clean        one-click Excel cleaning + report
Phase 2: /api/agent/run    plain-English instruction -> AI plan -> validated -> executed
         /api/agent/status shows whether Claude or the mock planner is active

Run:  python app.py      then open http://127.0.0.1:5000
"""
import uuid
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_from_directory
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

import config
from nexora.agent import run_agent
from nexora.excel_cleaner import CleaningError
from nexora.planner import planner_status
from nexora.tasks import clean_and_report


def create_app(upload_dir=None, output_dir=None, anthropic_client=None):
    """`anthropic_client` lets tests inject a fake Claude client. Normally it is None."""
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = config.MAX_UPLOAD_MB * 1024 * 1024
    upload_dir = Path(upload_dir or config.UPLOAD_DIR)
    output_dir = Path(output_dir or config.OUTPUT_DIR)
    upload_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    # ---------------- shared upload helpers ---------------- #
    def _check_upload():
        """Returns (file, safe_name, error_response). Same rules for every endpoint."""
        file = request.files.get("file")
        if file is None or file.filename == "":
            return None, None, (jsonify(ok=False, error="Please choose a file first."), 400)
        name = secure_filename(file.filename)
        if Path(name).suffix.lower() not in config.ALLOWED_EXTENSIONS:
            return None, None, (jsonify(ok=False, error="Only .xlsx and .csv files are supported."), 400)
        return file, name, None

    def _save_upload(file, name):
        saved = upload_dir / f"{uuid.uuid4().hex[:8]}_{name}"
        file.save(saved)
        return saved

    # ---------------- pages ---------------- #
    @app.route("/")
    def index():
        return render_template("index.html", max_mb=config.MAX_UPLOAD_MB,
                               max_chars=config.MAX_INSTRUCTION_CHARS)

    @app.route("/sample")
    def sample_file():
        return send_from_directory(config.BASE_DIR / "sample_data", "messy_sales.xlsx", as_attachment=True)

    @app.route("/download/<path:filename>")
    def download(filename):
        # send_from_directory refuses paths outside output_dir (blocks ../ tricks)
        return send_from_directory(output_dir, filename, as_attachment=True)

    # ---------------- Phase 1 API (unchanged behaviour) ---------------- #
    @app.route("/api/clean", methods=["POST"])
    def api_clean():
        file, name, error = _check_upload()
        if error:
            return error
        saved = _save_upload(file, name)
        try:
            result = clean_and_report(saved, output_dir, source_name=name)
        except CleaningError as exc:               # expected problems: bad file, empty file...
            return jsonify(ok=False, error=str(exc)), 400
        except Exception:                          # anything unexpected
            app.logger.exception("Unexpected error while cleaning %s", name)
            return jsonify(ok=False, error="Something went wrong while processing the file."), 500
        finally:
            saved.unlink(missing_ok=True)          # never keep the user's upload

        result.pop("output_path", None)            # don't expose server paths
        result["ok"] = True
        result["source_name"] = name
        result["download_url"] = f"/download/{result['output_file']}"
        return jsonify(result)

    # ---------------- Phase 2 API: the AI agent ---------------- #
    @app.route("/api/agent/status")
    def api_agent_status():
        return jsonify(planner_status())           # mode + model only; the key is never exposed

    @app.route("/api/agent/run", methods=["POST"])
    def api_agent_run():
        file, name, error = _check_upload()
        if error:
            return error
        instruction = (request.form.get("instruction") or "").strip()
        if not instruction:
            return jsonify(ok=False, error="Please describe what you want NEXORA to do."), 400
        if len(instruction) > config.MAX_INSTRUCTION_CHARS:
            return jsonify(ok=False, error=f"The instruction is too long (limit {config.MAX_INSTRUCTION_CHARS} characters)."), 400

        saved = _save_upload(file, name)
        try:
            result = run_agent(saved, instruction, output_dir, source_name=name, client=anthropic_client)
        except CleaningError as exc:
            return jsonify(ok=False, error=str(exc)), 400
        except Exception:
            app.logger.exception("Unexpected error in agent run for %s", name)
            return jsonify(ok=False, error="Something went wrong while running the agent."), 500
        finally:
            saved.unlink(missing_ok=True)

        result["ok"] = True
        result["source_name"] = name
        result["download_url"] = f"/download/{result['output_file']}" if result["output_file"] else None
        return jsonify(result)

    @app.errorhandler(RequestEntityTooLarge)
    def too_large(_):
        return jsonify(ok=False, error=f"File is too large (limit {config.MAX_UPLOAD_MB} MB)."), 413

    return app


if __name__ == "__main__":
    create_app().run(debug=True)
