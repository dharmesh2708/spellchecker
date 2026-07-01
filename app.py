"""
app.py — Flask web front-end for the essay spell-checker.

Routes
------
  GET  /                     Upload page
  POST /upload               Accept one or more .docx files, process, return JSON
  GET  /status/<job_id>      Poll processing status (JSON)
  GET  /download/<filename>  Download a corrected file
  GET  /results/<job_id>     Results summary page
"""

import os
import uuid
import threading
from flask import Flask, render_template, request, jsonify, send_file, url_for

from spellcheck import process_docx
from werkzeug.utils import secure_filename

app = Flask(__name__)

import tempfile

UPLOAD_FOLDER = os.path.join(tempfile.gettempdir(), "uploads")
OUTPUT_FOLDER = os.path.join(tempfile.gettempdir(), "outputs")
ALLOWED_EXT   = {"docx"}

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024   # 50 MB limit

# In-memory job registry  { job_id: { status, files: [{...}], errors: [...] } }
_jobs: dict = {}
_jobs_lock = threading.Lock()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXT


def _run_job(job_id: str, file_pairs: list[tuple[str, str]]):
    """Background thread: process each (input, output) pair and update job state."""
    with _jobs_lock:
        _jobs[job_id]["status"] = "running"

    results = []
    for src, dest, original_name in file_pairs:
        try:
            stats = process_docx(src, dest)
            results.append({
                "filename":     original_name,
                "output":       os.path.basename(dest),
                "status":       "done",
                "runs_changed": stats["runs_changed"],
                "paras":        stats["paragraphs_changed"],
                "tables":       stats["tables_changed"],
                "corrections":  stats.get("corrections_made", []),
            })
        except Exception as exc:
            results.append({
                "filename": original_name,
                "status":   "error",
                "error":    str(exc),
            })

    with _jobs_lock:
        _jobs[job_id]["files"]  = results
        _jobs[job_id]["status"] = "done"


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    uploaded = request.files.getlist("files")
    if not uploaded or all(f.filename == "" for f in uploaded):
        return jsonify({"error": "No files selected"}), 400

    valid_files = [f for f in uploaded if f and allowed_file(f.filename)]
    if not valid_files:
        return jsonify({"error": "Only .docx files are supported"}), 400

    job_id   = str(uuid.uuid4())
    job_dir  = os.path.join(OUTPUT_FOLDER, job_id)
    os.makedirs(job_dir, exist_ok=True)

    file_pairs = []
    for f in valid_files:
        safe_name = secure_filename(f.filename)
        src  = os.path.join(UPLOAD_FOLDER, f"{job_id}_{safe_name}")
        dest = os.path.join(job_dir, safe_name)
        f.save(src)
        file_pairs.append((src, dest, f.filename))

    with _jobs_lock:
        _jobs[job_id] = {
            "status": "queued",
            "files":  [],
            "total":  len(file_pairs),
        }

    # Run synchronously instead of in a background thread
    # Vercel Serverless Functions freeze upon returning a response.
    _run_job(job_id, file_pairs)

    return jsonify({"job_id": job_id})


@app.route("/status/<job_id>")
def status(job_id: str):
    with _jobs_lock:
        job = _jobs.get(job_id)
    if not job:
        return jsonify({"error": "Unknown job"}), 404
    return jsonify(job)


@app.route("/processing/<job_id>")
def processing(job_id: str):
    with _jobs_lock:
        if job_id not in _jobs:
            return "Job not found", 404
    return render_template("processing.html", job_id=job_id)


@app.route("/results/<job_id>")
def results(job_id: str):
    with _jobs_lock:
        job = _jobs.get(job_id)
    if not job:
        return "Job not found", 404
    return render_template("results.html", job_id=job_id, job=job)


@app.route("/download/<job_id>/<filename>")
def download(job_id: str, filename: str):
    safe = secure_filename(filename)
    path = os.path.join(OUTPUT_FOLDER, job_id, safe)
    if not os.path.exists(path):
        return "File not found", 404
    return send_file(path, as_attachment=True, download_name=f"corrected_{safe}")


if __name__ == "__main__":
    app.run(debug=True)