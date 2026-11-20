"""Internal browser UI and job handoff to one Windows worker."""

import gzip
import os
import secrets
from dataclasses import dataclass, field
from hmac import compare_digest
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Condition, Lock, Thread
from time import monotonic, perf_counter, sleep
from zipfile import BadZipFile, ZipFile

from flask import Flask, abort, jsonify, render_template, request, send_file, session
from openpyxl import DEFUSEDXML
from werkzeug.exceptions import HTTPException

from .actions import workspace_identity
from .config import DEFAULTS, load_config
from .results import DOCUMENT_FIELDS, read_report
from .reviewers import parse_names
from .workbook import MANAGER_HEADERS

LEASE_SECONDS = 60
RESULT_SECONDS = 3600
MAX_CLAIM_WAIT = 25.0
MAX_JOB_WAIT = 10.0
GZIP_MIN_BYTES = 1024
ACTIVE_STATES = {"queued", "running"}
DOCUMENT_HEADERS = tuple(
    "Workspace" if key == "url" else label for key, label in DOCUMENT_FIELDS
)
UPLOAD_ERROR = "Choose an unencrypted .xlsx within the workbook size limit."


@dataclass
class Job:
    owner: str
    directory: TemporaryDirectory
    names: list[str]
    created: float
    state: str = "queued"
    updated: float = field(init=False)
    processed: int = 0
    total: int = 0
    stage: str = "queued"
    counts: dict = field(default_factory=dict)
    revision: int = 0
    message: str = ""
    result: dict | None = None

    def __post_init__(self):
        self.updated = self.created

    @property
    def source(self):
        return Path(self.directory.name) / "source.xlsx"

    @property
    def output(self):
        return Path(self.directory.name) / "report.xlsx"

    def finish(self, state, *, message="", result=None):
        self.state, self.updated = state, monotonic()
        self.stage = state
        self.message, self.result = message, result
        self.revision += 1
        self.names.clear()
        self.source.unlink(missing_ok=True)


def validate_upload(path, expanded_limit):
    with ZipFile(path) as archive:
        members = archive.infolist()
        if (
            "xl/workbook.xml" not in archive.namelist()
            or sum(member.file_size for member in members) > expanded_limit
            or any(member.flag_bits & 1 for member in members)
        ):
            raise ValueError(UPLOAD_ERROR)


def _canonical_url(url):
    try:
        return workspace_identity(url)[1]
    except ValueError:
        return ""


def _wait_seconds(limit):
    return min(max(request.args.get("wait", default=0.0, type=float) or 0.0, 0.0), limit)


def report_view(path):
    """Read report display data using streaming read_only workbook access."""
    status, managers, documents, summary_rows = read_report(path, read_only=True)
    summary = [
        ["" if key is None else str(key), "" if val is None else val]
        for key, val in summary_rows
    ]
    metrics = {key: val for key, val in summary_rows if key is not None}
    counts = {
        "Qualified": int(metrics.get("Qualified rows") or 0),
        "Yes": int(metrics.get("Yes") or 0),
        "No": int(metrics.get("No") or 0),
        "Unresolved Actions": int(metrics.get("Unresolved Actions") or 0),
        "Unverified": int(metrics.get("Unresolved eligibility") or 0),
        "Excluded": int(metrics.get("Excluded rows") or 0),
        "Duplicate": int(metrics.get("Duplicate rows skipped") or 0),
        "Unique documents": int(metrics.get("Unique documents") or 0),
        "Processing seconds": metrics.get("Processing seconds before export") or 0,
    }
    rows = [(*row[:9], _canonical_url(row[9]), row[10]) for row in documents]
    return {
        "status": status,
        "managers": managers,
        "documents": rows,
        "document_headers": DOCUMENT_HEADERS,
        "manager_headers": MANAGER_HEADERS,
        "summary": summary,
        "counts": counts,
    }


def create_app(settings=None):
    if not DEFUSEDXML:
        raise ValueError("Install defusedxml and enable hardened workbook XML parsing.")
    app = Flask(__name__)
    secret_file = os.getenv("XCCB_WORKER_SECRET_FILE")
    secret_path = Path(secret_file) if secret_file else None
    config_file = os.getenv("XCCB_REPORT_CONFIG")
    app.config.from_mapping(
        SECRET_KEY=secrets.token_bytes(32),
        SESSION_COOKIE_NAME="__Host-xccb",
        SESSION_COOKIE_SECURE=True,
        SESSION_COOKIE_SAMESITE="Strict",
        MAX_CONTENT_LENGTH=int(os.getenv("XCCB_MAX_UPLOAD_MIB", "25")) * 1024**2,
        MAX_REPORT_BYTES=int(os.getenv("XCCB_MAX_REPORT_MIB", "50")) * 1024**2,
        MAX_EXPANDED_BYTES=int(os.getenv("XCCB_MAX_EXPANDED_MIB", "250")) * 1024**2,
        MAX_JOBS=int(os.getenv("XCCB_MAX_JOBS", "12")),
        JOB_SECONDS=int(os.getenv("XCCB_JOB_TIMEOUT_SECONDS", "3600")),
        REPORTS_ENABLED=os.getenv("XCCB_ENABLE_REPORTS") == "1",
        WORKER_SECRET=secret_path.read_text(encoding="utf-8-sig").strip()
        if secret_path and secret_path.is_file()
        else "",
        REPORT_CONFIG=load_config(config_file, use_preferences=False)
        if config_file
        else DEFAULTS,
    )
    app.config.update(settings or {})
    if app.config["REPORTS_ENABLED"] and len(app.config["WORKER_SECRET"]) < 32:
        raise ValueError("Configure a worker secret of at least 32 characters.")
    if any(
        app.config[key] < 1
        for key in (
            "MAX_CONTENT_LENGTH",
            "MAX_REPORT_BYTES",
            "MAX_EXPANDED_BYTES",
            "MAX_JOBS",
            "JOB_SECONDS",
        )
    ):
        raise ValueError("Web request and job limits must be positive.")
    max_upload_mib = max(1, app.config["MAX_CONTENT_LENGTH"] // 1024**2)
    jobs = {}
    lock = Condition(Lock())
    worker_seen = None
    worker_defaults = []

    def worker_online():
        return worker_seen is not None and monotonic() - worker_seen < LEASE_SECONDS

    def effective_defaults():
        configured = app.config["REPORT_CONFIG"]["reviewer_names"]
        return list(configured if configured else worker_defaults)

    def finish(job, state, *, message="", result=None):
        job.finish(state, message=message, result=result)
        lock.notify_all()

    def reap():
        now = monotonic()
        changed = False
        for key, job in list(jobs.items()):
            if job.state in ACTIVE_STATES:
                if now - job.created >= app.config["JOB_SECONDS"]:
                    job.finish(
                        "failed", message="The report timed out. Submit it again."
                    )
                    changed = True
                elif job.state == "running" and now - job.updated >= LEASE_SECONDS:
                    job.finish(
                        "failed",
                        message="The Windows worker disconnected. Submit the workbook again.",
                    )
                    changed = True
            elif now - job.updated >= RESULT_SECONDS:
                job.directory.cleanup()
                del jobs[key]
                changed = True
        if changed:
            lock.notify_all()

    def sweep():
        while True:
            sleep(15)
            try:
                with lock:
                    reap()
            except OSError:
                app.logger.error("Could not clean up expired report files")

    if not app.testing:
        Thread(target=sweep, name="report-expiry", daemon=True).start()

    @app.before_request
    def authorize():
        nonlocal worker_seen
        if request.path.startswith("/worker/"):
            auth = request.headers.get("Authorization", "")
            secret = app.config["WORKER_SECRET"]
            if (
                not secret
                or not auth.startswith("Bearer ")
                or not compare_digest(
                    auth[7:].encode(),
                    secret.encode(),
                )
            ):
                abort(401)
            with lock:
                worker_seen = monotonic()
        elif (
            request.method == "POST" and request.headers.get("X-Report-Request") != "1"
        ):
            abort(403)

    @app.after_request
    def protect(response):
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["Referrer-Policy"] = "no-referrer"
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'"
        )
        if (
            not response.direct_passthrough
            and response.status_code == 200
            and "Content-Encoding" not in response.headers
            and (response.content_type or "").startswith(("application/json", "text/"))
        ):
            response.vary.add("Accept-Encoding")
            if "gzip" in request.accept_encodings:
                body = response.get_data()
                if len(body) >= GZIP_MIN_BYTES:
                    response.set_data(gzip.compress(body, compresslevel=5))
                    response.headers["Content-Encoding"] = "gzip"
        return response

    @app.errorhandler(HTTPException)
    def error(exc):
        return jsonify(error=exc.description), exc.code

    @app.get("/")
    def index():
        session.setdefault("owner", secrets.token_urlsafe(32))
        with lock:
            defaults = effective_defaults()
        return render_template(
            "report.html",
            defaults=defaults,
            max_upload_mib=max_upload_mib,
        )

    @app.get("/healthz")
    def health():
        return {"status": "ok"}

    @app.get("/api/status")
    def status():
        with lock:
            reap()
            return {
                "enabled": app.config["REPORTS_ENABLED"],
                "worker_online": worker_online(),
                "active_jobs": sum(job.state in ACTIVE_STATES for job in jobs.values()),
                "max_upload_mib": max_upload_mib,
                "default_names": effective_defaults(),
            }

    @app.post("/api/jobs")
    def submit():
        owner = session.get("owner")
        if owner is None:
            abort(403)
        if not app.config["REPORTS_ENABLED"]:
            abort(503, "Live reporting is disabled.")
        upload = request.files.get("workbook")
        if upload is None or not (upload.filename or "").lower().endswith(".xlsx"):
            abort(400, "Choose a Forum Reviewers .xlsx workbook.")
        directory = TemporaryDirectory(prefix="xccb-web-")
        job = Job(
            owner, directory, parse_names(request.form.get("names", "")), monotonic()
        )
        retained = False
        try:
            upload.save(job.source)
            try:
                validate_upload(job.source, app.config["MAX_EXPANDED_BYTES"])
            except (BadZipFile, ValueError):
                abort(400, UPLOAD_ERROR)
            with lock:
                reap()
                if not worker_online():
                    abort(503, "The Windows worker is offline.")
                previous = next(
                    (key for key, item in jobs.items() if item.owner == owner), None
                )
                if previous is not None:
                    item = jobs[previous]
                    if item.state in ACTIVE_STATES:
                        abort(
                            409,
                            "A report is already in progress in this browser session.",
                        )
                    item.directory.cleanup()
                    del jobs[previous]
                if len(jobs) >= app.config["MAX_JOBS"]:
                    abort(429, "The report service is busy. Try again later.")
                key = secrets.token_hex(16)
                jobs[key] = job
                retained = True
                lock.notify_all()
            return {"id": key}, 202
        finally:
            if not retained:
                directory.cleanup()

    def owned_job(key):
        reap()
        job = jobs.get(key)
        if job is None or job.owner != session.get("owner"):
            abort(404, "This report is unavailable or has expired.")
        return job

    @app.get("/api/jobs/<key>")
    def job_status(key):
        since = request.args.get("revision", type=int)
        wait = _wait_seconds(MAX_JOB_WAIT)
        deadline = perf_counter() + wait
        with lock:
            job = owned_job(key)
            while (
                wait > 0
                and since is not None
                and job.state in ACTIVE_STATES
                and job.revision <= since
            ):
                remaining = deadline - perf_counter()
                if remaining <= 0:
                    break
                lock.wait(timeout=remaining)
                job = owned_job(key)
            now = monotonic()
            elapsed = round(
                max(
                    0.0,
                    (now if job.state in ACTIVE_STATES else job.updated) - job.created,
                ),
                1,
            )
            queue_position = (
                sum(
                    1
                    for item in jobs.values()
                    if item.state == "queued" and item.created < job.created
                )
                + int(any(item.state == "running" for item in jobs.values()))
                if job.state == "queued"
                else 0
            )
            return {
                "state": job.state,
                "stage": job.stage,
                "processed": job.processed,
                "total": job.total,
                "counts": job.counts,
                "elapsed": elapsed,
                "queue_position": queue_position,
                "revision": job.revision,
                "message": job.message,
                "result": job.result,
            }

    @app.post("/api/jobs/<key>/cancel")
    def cancel_job(key):
        with lock:
            job = owned_job(key)
            if job.state in ACTIVE_STATES:
                finish(job, "cancelled", message="Report cancelled.")
            return {"state": job.state}

    @app.get("/api/jobs/<key>/excel")
    def excel(key):
        with lock:
            job = owned_job(key)
            if job.state != "complete":
                abort(409, "The Excel report is not ready.")
            return send_file(
                job.output,
                as_attachment=True,
                download_name="Flawless_Submission.xlsx",
                conditional=False,
                etag=False,
            )

    def running_job(key):
        reap()
        job = jobs.get(key)
        if job is None or job.state != "running":
            abort(404, "The job is no longer running.")
        return job

    @app.post("/worker/claim")
    def claim():
        nonlocal worker_seen, worker_defaults
        claim_payload = request.get_json(silent=True)
        raw_defaults = (
            claim_payload.get("default_names")
            if isinstance(claim_payload, dict)
            else None
        )
        parsed_defaults = (
            parse_names(
                "\n".join(item for item in raw_defaults if isinstance(item, str))
            )
            if isinstance(raw_defaults, list) and len(raw_defaults) <= 500
            else None
        )
        deadline = perf_counter() + _wait_seconds(MAX_CLAIM_WAIT)
        with lock:
            if parsed_defaults is not None:
                worker_defaults = parsed_defaults
            while True:
                reap()
                if app.config["REPORTS_ENABLED"] and not any(
                    job.state == "running" for job in jobs.values()
                ):
                    for key, job in jobs.items():
                        if job.state == "queued":
                            job.state, job.stage = "running", "starting"
                            job.updated = worker_seen = monotonic()
                            job.revision += 1
                            lock.notify_all()
                            return {
                                "id": key,
                                "names": list(job.names),
                                "config": app.config["REPORT_CONFIG"],
                                "timeout": app.config["JOB_SECONDS"]
                                - (job.updated - job.created),
                            }
                remaining = deadline - perf_counter()
                if remaining <= 0:
                    return "", 204
                lock.wait(timeout=min(remaining, 5.0))
                worker_seen = monotonic()

    @app.get("/worker/jobs/<key>/source")
    def source(key):
        with lock:
            job = running_job(key)
            return send_file(job.source, conditional=False, etag=False)

    @app.post("/worker/jobs/<key>/progress")
    def progress(key):
        payload = request.get_json()
        if not isinstance(payload, dict):
            abort(400, "Expected a nonnegative processed row count.")
        processed = payload.get("processed")
        if type(processed) is not int or processed < 0:
            abort(400, "Expected a nonnegative processed row count.")
        total = payload.get("total", 0)
        if type(total) is not int or total < 0:
            abort(400, "Expected a nonnegative total row count.")
        stage = payload.get("stage", "checking")
        if not isinstance(stage, str) or len(stage) > 40:
            abort(400, "Invalid progress stage.")
        raw_counts = payload.get("counts")
        counts = {}
        if raw_counts is not None:
            if not isinstance(raw_counts, dict) or any(
                not isinstance(k, str) or type(v) is not int or v < 0
                for k, v in raw_counts.items()
            ):
                abort(400, "Invalid progress counts.")
            counts = dict(raw_counts)
        with lock:
            job = running_job(key)
            job.updated = monotonic()
            changed = (
                job.processed != processed
                or job.total != total
                or job.stage != stage
                or job.counts != counts
            )
            job.processed = processed
            job.total = max(job.total, total, processed)
            job.stage = stage
            if counts:
                job.counts = counts
            if changed:
                job.revision += 1
                lock.notify_all()
        return "", 204

    @app.post("/worker/jobs/<key>/failed")
    def failed(key):
        with lock:
            finish(
                running_job(key),
                "failed",
                message="The worker could not finish the report. Check the workbook or contact the report operator.",
            )
        return "", 204

    @app.post("/worker/jobs/<key>/result")
    def complete(key):
        with lock:
            running_job(key)
        request.max_content_length = app.config["MAX_REPORT_BYTES"]
        output = request.files.get("report")
        if output is None:
            abort(400, "Expected the generated report.")
        with TemporaryDirectory(prefix="xccb-result-") as directory:
            staged = Path(directory) / "report.xlsx"
            output.save(staged)
            try:
                validate_upload(staged, app.config["MAX_EXPANDED_BYTES"])
                result = report_view(staged)
            except (
                BadZipFile,
                ValueError,
                KeyError,
                OSError,
                SyntaxError,
                TypeError,
            ):
                with lock:
                    finish(
                        running_job(key),
                        "failed",
                        message="The worker returned an invalid report.",
                    )
                abort(422, "The worker returned an invalid report.")
            with lock:
                job = running_job(key)
                staged.replace(job.output)
                finish(job, "complete", result=result)
        return "", 204

    return app
