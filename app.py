"""Flask web app for Word .docx formatting."""

import os
import uuid
import json
import tempfile
import atexit
import threading
import time
from pathlib import Path

from flask import Flask, render_template, request, jsonify, send_file, abort

from formatter import FormatOptions, CHINESE_JOURNAL_OPTIONS, apply_formatting, extract_preview

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB

UPLOAD_FOLDER = Path(os.environ.get("UPLOAD_FOLDER", "uploads")).resolve()
UPLOAD_FOLDER.mkdir(parents=True, exist_ok=True)

# In-memory registry: job_id -> output_file_path
_jobs: dict[str, Path] = {}
_lock = threading.Lock()


class UserError(Exception):
    """User-facing error with a safe message."""
    pass


# --- Cleanup ---

def _cleanup_job(job_id: str) -> None:
    with _lock:
        outpath = _jobs.pop(job_id, None)
    if outpath and outpath.exists():
        outpath.unlink(missing_ok=True)


def _cleanup_stale_files() -> None:
    """Remove uploaded/formatted files older than 30 minutes."""
    now = time.time()
    for f in UPLOAD_FOLDER.glob("*"):
        if f.is_file() and now - f.stat().st_mtime > 1800:
            f.unlink(missing_ok=True)


def _start_cleanup_thread() -> None:
    def loop():
        while True:
            time.sleep(600)  # every 10 minutes
            _cleanup_stale_files()
    t = threading.Thread(target=loop, daemon=True)
    t.start()


_start_cleanup_thread()
atexit.register(lambda: [f.unlink(missing_ok=True) for f in UPLOAD_FOLDER.glob("*")])


# --- Routes ---

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/health")
def health():
    return jsonify({"status": "ok"})


@app.route("/format", methods=["POST"])
def format_docx():
    if "file" not in request.files:
        raise UserError("未选择文件。")
    file = request.files["file"]
    if file.filename == "":
        raise UserError("未选择文件。")
    if not file.filename.lower().endswith(".docx"):
        raise UserError("仅支持 .docx 格式的文件。")

    # Save uploaded file
    job_id = uuid.uuid4().hex
    safe_name = Path(file.filename).stem
    safe_name = "".join(c for c in safe_name if c.isalnum() or c in " ._-") or "document"
    src_path = UPLOAD_FOLDER / f"{job_id}_{safe_name}.docx"
    file.save(str(src_path))

    # Determine format options
    preset = request.form.get("preset", "custom")
    if preset == "cn":
        opts = CHINESE_JOURNAL_OPTIONS
    elif preset == "none":
        opts = FormatOptions()
    else:
        opts = FormatOptions()
        custom = request.form.get("options")
        if custom:
            data = json.loads(custom)
            opts = FormatOptions(**{k: v for k, v in data.items() if v is not None})

    try:
        before = extract_preview(str(src_path))
        out_path = apply_formatting(str(src_path), opts)
        after = extract_preview(out_path)
    except Exception as e:
        src_path.unlink(missing_ok=True)
        raise UserError(f"文件处理失败：{e}")

    preview = {
        "before": before,
        "after": after,
        "options": {
            "preset": preset,
            "font_name": opts.font_name,
            "font_size": opts.font_size,
            "line_spacing": opts.line_spacing,
            "paper_size": opts.paper_size,
            "margin_top": opts.margin_top,
            "margin_bottom": opts.margin_bottom,
            "margin_left": opts.margin_left,
            "margin_right": opts.margin_right,
            "page_number_position": opts.page_number_position,
            "title_font_name": opts.title_font_name,
            "title_font_size": opts.title_font_size,
            "heading_font_name": opts.heading_font_name,
            "heading_font_size": opts.heading_font_size,
            "first_line_indent": opts.first_line_indent,
            "header_text": opts.header_text,
        },
    }

    # Move output to managed location
    dest = UPLOAD_FOLDER / f"{job_id}_formatted_{safe_name}.docx"
    Path(out_path).replace(dest)
    src_path.unlink(missing_ok=True)

    with _lock:
        _jobs[job_id] = dest

    download_name = f"formatted_{safe_name}.docx"
    return jsonify({"job_id": job_id, "filename": download_name, "preview": preview})


@app.route("/download/<job_id>")
def download(job_id):
    with _lock:
        outpath = _jobs.get(job_id)
    if outpath is None or not outpath.exists():
        abort(404)
    download_name = f"formatted_{Path(outpath).name.split('_', 2)[-1]}"
    response = send_file(
        str(outpath),
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    # Clean up after the response has been fully sent
    response.call_on_close(lambda: _cleanup_job(job_id))
    return response


# --- Error handlers ---

@app.errorhandler(UserError)
def handle_user_error(e):
    return jsonify({"error": str(e)}), 400


@app.errorhandler(413)
def handle_too_large(e):
    return jsonify({"error": "文件超过大小限制（最大 16 MB）。"}), 413


@app.errorhandler(404)
def handle_not_found(e):
    return jsonify({"error": "页面未找到。"}), 404


@app.errorhandler(Exception)
def handle_server_error(e):
    app.logger.exception("Unexpected error")
    return jsonify({"error": "服务器内部错误，请重试。"}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
