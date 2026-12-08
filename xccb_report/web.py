"""Internal browser UI and job handoff to one Windows worker."""

import gzip
import hashlib
import os
import secrets
import shutil
from dataclasses import dataclass, field
from hmac import compare_digest
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Condition, Event, Lock, Thread
from time import monotonic, perf_counter, sleep
from zipfile import BadZipFile, ZipFile

from flask import Flask, abort, jsonify, render_template, request, send_file, session
from openpyxl import DEFUSEDXML
from werkzeug.exceptions import HTTPException

from . import report_server
from .actions import workspace_identity
from .config import DEFAULTS, load_config
from .organizations import OrganizationCache
from .pipeline import report
from .results import DOCUMENT_FIELDS, document_row, read_report
from .reviewers import parse_names
from .site import WindowsReader
from .workbook import MANAGER_HEADERS

LEASE_SECONDS = 60
RESULT_SECONDS = 3600
UPLOAD_IDLE_SECONDS = 900
UPLOAD_CHUNK_BYTES = 512 * 1024
MAX_CLAIM_WAIT = 25.0
MAX_JOB_WAIT = 10.0
GZIP_MIN_BYTES = 1024
ACTIVE_STATES = {"queued", "running"}
DOCUMENT_HEADERS = tuple(
    "Workspace" if key == "url" else label for key, label in DOCUMENT_FIELDS
)
UPLOAD_ERROR = "Choose an unencrypted .xlsx workbook."


def _optional_mib(env_name):
    raw = os.getenv(env_name, "").strip()
    if not raw:
        return None
    return int(raw) * 1024**2


def _owner_storage_id(owner):
    return hashlib.sha256(owner.encode("utf-8")).hexdigest()[:24]


def _prune_empty_dirs(path, stop_at):
    current = path
    while current != stop_at and stop_at in current.parents:
        try:
            current.rmdir()
        except OSError:
            break
        current = current.parent


@dataclass
class StagedUpload:
    owner: str
    owner_root: Path
    directory: Path
    filename: str
    created: float
    updated: float = field(init=False)
    next_index: int = 0
    size: int = 0

    def __post_init__(self):
        self.updated = self.created

    @property
    def source(self):
        return self.directory / "source.xlsx"

    def cleanup(self, stop_at):
        shutil.rmtree(self.directory, ignore_errors=True)
        _prune_empty_dirs(self.directory.parent, stop_at)


@dataclass
class Job:
    owner: str
    owner_root: Path
    directory: Path
    names: list[str]
    created: float
    applied_names: list[str] = field(init=False)
    state: str = "queued"
    updated: float = field(init=False)
    processed: int = 0
    total: int = 0
    stage: str = "queued"
    counts: dict = field(default_factory=dict)
    documents: list = field(default_factory=list)
    managers: dict = field(default_factory=dict)
    revision: int = 0
    message: str = ""
    result: dict | None = None
    reapplying: bool = False
    cancel_event: Event = field(default_factory=Event)

    def __post_init__(self):
        self.updated = self.created
        self.applied_names = list(self.names)

    @property
    def source(self):
        return self.directory / "source.xlsx"

    @property
    def output(self):
        return self.directory / "report.xlsx"

    def cleanup(self, stop_at):
        shutil.rmtree(self.directory, ignore_errors=True)
        _prune_empty_dirs(self.directory.parent, stop_at)

    def finish(self, state, *, message="", result=None, keep_source=False):
        self.cancel_event.set()
        self.state, self.updated = state, monotonic()
        self.stage = state
        self.message, self.result = message, result
        self.revision += 1
        self.names.clear()
        self.documents.clear()
        self.managers.clear()
        if not keep_source:
            self.source.unlink(missing_ok=True)


def validate_upload(path, expanded_limit=None):
    with ZipFile(path) as archive:
        members = archive.infolist()
        if (
            "xl/workbook.xml" not in archive.namelist()
            or (
                expanded_limit is not None
                and sum(member.file_size for member in members) > expanded_limit
            )
            or any(member.flag_bits & 1 for member in members)
        ):
            raise ValueError(UPLOAD_ERROR)


def _canonical_url(url):
    try:
        return workspace_identity(url)[1]
    except ValueError:
        return ""


def _live_document_row(document):
    row = document_row(
        document.get("result"),
        document.get("document"),
        document.get("title"),
        document.get("manager"),
        document.get("phase"),
        document.get("submitted"),
        document.get("url"),
        document.get("matches"),
        document.get("reasons"),
        document.get("organization", "Unresolved"),
        document.get("activity"),
        document.get("reviewers"),
    )
    return (*row[:9], _canonical_url(row[9]), row[10])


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
    worker_secret = (
        secret_path.read_text(encoding="utf-8-sig").strip()
        if secret_path and secret_path.is_file()
        else os.getenv("XCCB_WORKER_SECRET", "").strip()
    )
    studioai = os.getenv("XCCB_STUDIOAI") == "1"
    self_contained = os.getenv("XCCB_SELF_CONTAINED") == "1"
    frame_ancestors = (
        os.getenv(
            "XCCB_FRAME_ANCESTORS",
            "'self' https://*.mfg.intel.com" if studioai else "'none'",
        ).strip()
        or "'none'"
    )
    if any(ch in frame_ancestors for ch in ";\r\n"):
        raise ValueError("Invalid XCCB_FRAME_ANCESTORS policy.")
    config_file = os.getenv("XCCB_REPORT_CONFIG")
    app.config.from_mapping(
        SECRET_KEY=secrets.token_bytes(32),
        SESSION_COOKIE_NAME="xccb_session" if studioai else "__Host-xccb",
        SESSION_COOKIE_SECURE=True,
        SESSION_COOKIE_SAMESITE="Lax" if studioai else "Strict",
        FRAME_ANCESTORS=frame_ancestors,
        SELF_CONTAINED=self_contained,
        LOCAL_READER=None,
        ORG_CACHE_PATH=os.getenv("XCCB_ORG_CACHE_PATH", "/tmp/xccb-org-cache.txt"),
        STORAGE_DIR=os.getenv("XCCB_STORAGE_DIR", "").strip() or None,
        MAX_CONTENT_LENGTH=_optional_mib("XCCB_MAX_UPLOAD_MIB"),
        MAX_REPORT_BYTES=_optional_mib("XCCB_MAX_REPORT_MIB"),
        MAX_EXPANDED_BYTES=_optional_mib("XCCB_MAX_EXPANDED_MIB"),
        MAX_JOBS=int(os.getenv("XCCB_MAX_JOBS", "12")),
        JOB_SECONDS=int(os.getenv("XCCB_JOB_TIMEOUT_SECONDS", "3600")),
        REPORTS_ENABLED=os.getenv("XCCB_ENABLE_REPORTS") == "1",
        SSRS_ENABLED=os.getenv("XCCB_SSRS_ENABLED", "1").strip() != "0",
        SSRS_DEFAULT_DAYS=int(
            os.getenv("XCCB_SSRS_DEFAULT_DAYS", str(report_server.DEFAULT_LOOKBACK_DAYS))
        ),
        SSRS_CLIENT=None,
        WORKER_SECRET=worker_secret,
        REPORT_CONFIG=load_config(config_file, use_preferences=False)
        if config_file
        else DEFAULTS,
    )
    app.config.update(settings or {})
    ssrs_client = app.config.get("SSRS_CLIENT") or report_server.ReportServerClient(
        os.getenv("XCCB_USER", "").strip(),
        os.getenv("XCCB_PASSWORD", ""),
        default_days=app.config["SSRS_DEFAULT_DAYS"],
    )
    if (
        app.config["REPORTS_ENABLED"]
        and not app.config["SELF_CONTAINED"]
        and len(app.config["WORKER_SECRET"]) < 32
    ):
        raise ValueError("Configure a worker secret of at least 32 characters.")
    if any(
        app.config[key] is not None and app.config[key] < 1
        for key in (
            "MAX_CONTENT_LENGTH",
            "MAX_REPORT_BYTES",
            "MAX_EXPANDED_BYTES",
        )
    ) or any(app.config[key] < 1 for key in ("MAX_JOBS", "JOB_SECONDS")):
        raise ValueError("Web request and job limits must be positive.")
    max_upload_mib = (
        max(1, app.config["MAX_CONTENT_LENGTH"] // 1024**2)
        if app.config["MAX_CONTENT_LENGTH"] is not None
        else None
    )
    storage_temp = (
        None
        if app.config["STORAGE_DIR"]
        else TemporaryDirectory(prefix="xccb-web-storage-")
    )
    app._storage_temp = storage_temp
    storage_root = Path(app.config["STORAGE_DIR"] or storage_temp.name).resolve()
    (storage_root / "users").mkdir(parents=True, exist_ok=True)
    jobs = {}
    uploads = {}
    lock = Condition(Lock())
    worker_seen = None
    worker_defaults = []

    def is_owner(item, owner):
        return bool(owner) and compare_digest(item.owner, owner)

    def user_storage_root(owner):
        root = storage_root / "users" / _owner_storage_id(owner)
        root.mkdir(mode=0o700, parents=True, exist_ok=True)
        return root

    def allocate_user_dir(owner, kind, item_id):
        owner_root = user_storage_root(owner)
        directory = owner_root / kind / item_id
        directory.mkdir(mode=0o700, parents=True, exist_ok=True)
        return owner_root, directory

    def local_credentials_ready():
        return bool(
            app.config.get("LOCAL_READER") is not None
            or os.name == "nt"
            or (
                os.getenv("XCCB_USER", "").strip()
                and os.getenv("XCCB_PASSWORD", "")
            )
        )

    def worker_online():
        if app.config["SELF_CONTAINED"] and local_credentials_ready():
            return True
        return worker_seen is not None and monotonic() - worker_seen < LEASE_SECONDS

    def effective_defaults():
        configured = app.config["REPORT_CONFIG"]["reviewer_names"]
        return list(configured if configured else worker_defaults)

    def finish(job, state, *, message="", result=None, keep_source=False):
        job.finish(state, message=message, result=result, keep_source=keep_source)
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
                elif (
                    not app.config["SELF_CONTAINED"]
                    and job.state == "running"
                    and now - job.updated >= LEASE_SECONDS
                ):
                    job.finish(
                        "failed",
                        message="The Windows worker disconnected. Submit the workbook again.",
                    )
                    changed = True
            elif now - job.updated >= RESULT_SECONDS:
                job.cleanup(storage_root)
                del jobs[key]
                changed = True
        for upload_id, upload in list(uploads.items()):
            if now - upload.updated >= UPLOAD_IDLE_SECONDS:
                upload.cleanup(storage_root)
                del uploads[upload_id]
        if changed:
            lock.notify_all()

    def execute_local_job(job):
        config = app.config["REPORT_CONFIG"] | {
            "reviewer_names": list(job.names),
            "assigned_by_names": list(job.names),
            "action_scope": "document",
            "reuse_evidence": True,
            "live_cache_minutes": max(60, RESULT_SECONDS // 60),
        }
        reader_cls = app.config.get("LOCAL_READER") or WindowsReader
        reader = reader_cls(
            interval=config["request_interval_seconds"],
            transport=config["http_transport"],
            cancel=job.cancel_event,
        )
        try:
            def on_stage(qualified_total, _unique_documents):
                with lock:
                    if job.state == "running":
                        job.total = max(job.total, int(qualified_total))
                        job.stage = "checking"
                        job.updated = monotonic()
                        job.revision += 1
                        lock.notify_all()

            def on_org_progress(message):
                if isinstance(message, str) and message.startswith("Organization lookup warning:"):
                    app.logger.warning("%s", message)
                with lock:
                    if job.state == "running":
                        job.stage = "organizations"
                        job.updated = monotonic()
                        job.revision += 1
                        lock.notify_all()

            def on_progress(counts, group, document):
                if document is None:
                    return
                formatted_doc = _live_document_row(document)
                formatted_group = list(group) if group is not None else None
                with lock:
                    if job.state == "running":
                        processed = int(counts.get("Qualified", 0)) if counts else 0
                        job.processed = processed
                        job.total = max(job.total, processed)
                        job.stage = "checking"
                        if counts:
                            job.counts = {k: int(v) for k, v in counts.items()}
                        job.documents.append(formatted_doc)
                        if formatted_group is not None:
                            job.managers[formatted_group[0]] = formatted_group
                        job.updated = monotonic()
                        job.revision += 1
                        lock.notify_all()

            cache_path = Path(app.config["ORG_CACHE_PATH"])
            cache_path.parent.mkdir(parents=True, exist_ok=True)
            os.environ.setdefault("LOCALAPPDATA", str(cache_path.parent))
            org_cache = OrganizationCache(cache_path)
            evidence_dir = job.owner_root / "evidence"
            evidence_dir.mkdir(mode=0o700, parents=True, exist_ok=True)
            report(
                job.source,
                job.output,
                config,
                evidence_dir,
                reader=reader,
                all_dates=True,
                on_progress=on_progress,
                on_stage=on_stage,
                on_organization_progress=on_org_progress,
                organization_cache=org_cache,
                cancel=job.cancel_event,
                include_local_paths=False,
            )
            validate_upload(job.output, app.config["MAX_EXPANDED_BYTES"])
            view = report_view(job.output)
            with lock:
                if job.state == "running":
                    finish(job, "complete", result=view, keep_source=True)
        except Exception as exc:  # noqa: BLE001
            with lock:
                if job.state == "running":
                    msg = str(exc)
                    if "HTTP 401" in msg or "HTTP 403" in msg:
                        user_msg = "xCCB authentication failed (HTTP 401/403). Verify XCCB_USER and XCCB_PASSWORD in StudioAI Secrets."
                    else:
                        user_msg = "Could not complete the live xCCB report (" + type(exc).__name__ + ")."
                    finish(job, "failed", message=user_msg)
        finally:
            close_fn = getattr(reader, "close", None)
            if callable(close_fn):
                close_fn()

    def local_worker_loop():
        while True:
            claimed_job = None
            with lock:
                reap()
                if (
                    app.config["REPORTS_ENABLED"]
                    and local_credentials_ready()
                    and not any(item.state == "running" for item in jobs.values())
                ):
                    for item in jobs.values():
                        if item.state == "queued":
                            item.state, item.stage = "running", "starting"
                            item.updated = monotonic()
                            item.revision += 1
                            claimed_job = item
                            lock.notify_all()
                            break
                if claimed_job is None:
                    lock.wait(timeout=5.0)
                    continue
            execute_local_job(claimed_job)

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
    if app.config["SELF_CONTAINED"] and (
        not app.testing or app.config.get("START_LOCAL_WORKER")
    ):
        Thread(target=local_worker_loop, name="self-contained-worker", daemon=True).start()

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
            f"default-src 'self'; frame-ancestors {app.config['FRAME_ANCESTORS']}; base-uri 'none'; form-action 'self'"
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

    def ssrs_ready():
        return bool(
            app.config["SSRS_ENABLED"]
            and (
                app.config.get("SSRS_CLIENT") is not None
                or local_credentials_ready()
            )
        )

    @app.get("/")
    def index():
        session.setdefault("owner", secrets.token_urlsafe(32))
        with lock:
            defaults = effective_defaults()
        return render_template(
            "report.html",
            defaults=defaults,
            max_upload_mib=max_upload_mib,
            chunk_size=UPLOAD_CHUNK_BYTES,
            ssrs_enabled=ssrs_ready(),
            ssrs_default_days=ssrs_client.default_days,
        )

    @app.get("/healthz")
    def health():
        return {"status": "ok"}

    @app.get("/api/status")
    def status():
        with lock:
            reap()
            self_mode = bool(app.config["SELF_CONTAINED"])
            return {
                "enabled": app.config["REPORTS_ENABLED"],
                "worker_online": worker_online(),
                "self_contained": self_mode,
                "ssrs_enabled": ssrs_ready(),
                "missing_credentials": self_mode and not local_credentials_ready(),
                "active_jobs": sum(job.state in ACTIVE_STATES for job in jobs.values()),
                "max_upload_mib": max_upload_mib,
                "chunk_size": UPLOAD_CHUNK_BYTES,
                "default_names": effective_defaults(),
            }

    @app.errorhandler(report_server.ReportServerUnavailable)
    def ssrs_unavailable(exc):
        cause = exc.__cause__
        while cause is not None and cause.__cause__ is not None:
            cause = cause.__cause__
        reason = type(cause).__name__ if cause else "ReportServerError"
        app.logger.warning("xCCB Report Server request failed (%s)", reason)
        return (
            jsonify(
                error=str(exc) or "The xCCB Report Server is unavailable.",
                reason=reason,
            ),
            503,
        )

    def enqueue_job(owner, owner_root, job_dir, key, names):
        with lock:
            reap()
            if not worker_online():
                abort(503, "The Windows worker is offline.")
            previous = next(
                (k for k, item in jobs.items() if is_owner(item, owner)), None
            )
            if previous is not None:
                item = jobs[previous]
                if item.state in ACTIVE_STATES:
                    abort(
                        409,
                        "A report is already in progress in this browser session.",
                    )
                item.cleanup(storage_root)
                del jobs[previous]
            if len(jobs) >= app.config["MAX_JOBS"]:
                abort(429, "The report service is busy. Try again later.")
            jobs[key] = Job(owner, owner_root, job_dir, names, monotonic())
            lock.notify_all()
        return key

    @app.post("/api/uploads/ssrs")
    def fetch_ssrs_upload():
        owner = session.get("owner")
        if owner is None:
            abort(403)
        if not app.config["REPORTS_ENABLED"]:
            abort(503, "Live reporting is disabled.")
        if not ssrs_ready():
            abort(503, "Live xCCB Report Server fetch is unavailable.")
        forum_id, start_date, end_date = ssrs_client.parse_request()
        upload_id = secrets.token_hex(16)
        with lock:
            reap()
            if not worker_online():
                abort(503, "The Windows worker is offline.")
            if any(
                is_owner(item, owner) and item.state in ACTIVE_STATES
                for item in jobs.values()
            ):
                abort(
                    409,
                    "A report is already in progress in this browser session.",
                )
            owner_root, upload_dir = allocate_user_dir(owner, "uploads", upload_id)
        staged = StagedUpload(
            owner=owner,
            owner_root=owner_root,
            directory=upload_dir,
            filename="ForumReviewers (Includes Metadata).xlsx",
            created=monotonic(),
        )
        retained = False
        try:
            try:
                ssrs_client.download_workbook(
                    forum_id,
                    start_date,
                    end_date,
                    staged.source,
                    app.config["MAX_CONTENT_LENGTH"],
                )
            except report_server.WorkbookTooLarge:
                abort(413, "Report Server workbook exceeds the upload size limit.")
            try:
                validate_upload(staged.source, app.config["MAX_EXPANDED_BYTES"])
            except (BadZipFile, ValueError):
                abort(400, UPLOAD_ERROR)
            staged.size = staged.source.stat().st_size
            staged.next_index = 1
            staged.updated = monotonic()
            with lock:
                for existing_id, existing in list(uploads.items()):
                    if is_owner(existing, owner):
                        existing.cleanup(storage_root)
                        del uploads[existing_id]
                uploads[upload_id] = staged
            retained = True
            return {
                "upload_id": upload_id,
                "filename": staged.filename,
                "size": staged.size,
            }, 201
        finally:
            if not retained:
                staged.cleanup(storage_root)

    @app.post("/api/uploads")
    def init_upload():
        owner = session.get("owner")
        if owner is None:
            abort(403)
        if not app.config["REPORTS_ENABLED"]:
            abort(503, "Live reporting is disabled.")
        payload = request.get_json(silent=True)
        filename = (
            payload.get("filename", "")
            if isinstance(payload, dict) and isinstance(payload.get("filename"), str)
            else ""
        ).strip()
        if not filename.lower().endswith(".xlsx"):
            abort(400, "Choose a Forum Reviewers .xlsx workbook.")
        upload_id = secrets.token_hex(16)
        with lock:
            reap()
            if not worker_online():
                abort(503, "The Windows worker is offline.")
            if any(
                is_owner(item, owner) and item.state in ACTIVE_STATES
                for item in jobs.values()
            ):
                abort(
                    409,
                    "A report is already in progress in this browser session.",
                )
            for existing_id, existing in list(uploads.items()):
                if is_owner(existing, owner):
                    existing.cleanup(storage_root)
                    del uploads[existing_id]
            owner_root, upload_dir = allocate_user_dir(owner, "uploads", upload_id)
            uploads[upload_id] = StagedUpload(
                owner=owner,
                owner_root=owner_root,
                directory=upload_dir,
                filename=filename,
                created=monotonic(),
            )
        return {"upload_id": upload_id, "chunk_size": UPLOAD_CHUNK_BYTES}, 201

    @app.post("/api/uploads/<upload_id>/chunk")
    def upload_chunk(upload_id):
        owner = session.get("owner")
        if owner is None:
            abort(403)
        index = request.args.get("index", type=int)
        if index is None or index < 0:
            abort(400, "Invalid upload chunk index.")
        chunk = request.get_data(cache=False)
        if not chunk:
            abort(400, "Empty upload chunk.")
        with lock:
            reap()
            staged = uploads.get(upload_id)
            if staged is None or not is_owner(staged, owner):
                abort(404, "This upload session is unavailable or has expired.")
            if index != staged.next_index:
                abort(409, "Out-of-order upload chunk.")
            limit = app.config["MAX_CONTENT_LENGTH"]
            if limit is not None and staged.size + len(chunk) > limit:
                staged.cleanup(storage_root)
                del uploads[upload_id]
                abort(413)
            with staged.source.open("ab") as fh:
                fh.write(chunk)
            staged.size += len(chunk)
            staged.next_index += 1
            staged.updated = monotonic()
            return {"received": staged.size, "next_index": staged.next_index}, 200

    @app.post("/api/uploads/<upload_id>/complete")
    def complete_upload(upload_id):
        owner = session.get("owner")
        if owner is None:
            abort(403)
        if not app.config["REPORTS_ENABLED"]:
            abort(503, "Live reporting is disabled.")
        payload = request.get_json(silent=True)
        raw_names = (
            payload.get("names", "")
            if isinstance(payload, dict) and isinstance(payload.get("names"), str)
            else ""
        )
        with lock:
            reap()
            staged = uploads.get(upload_id)
            if staged is None or not is_owner(staged, owner):
                abort(404, "This upload session is unavailable or has expired.")
            del uploads[upload_id]
        retained = False
        job_dir = None
        try:
            if not staged.source.is_file() or staged.size == 0:
                abort(400, UPLOAD_ERROR)
            try:
                validate_upload(staged.source, app.config["MAX_EXPANDED_BYTES"])
            except (BadZipFile, ValueError):
                abort(400, UPLOAD_ERROR)
            key = secrets.token_hex(16)
            jobs_parent = staged.owner_root / "jobs"
            jobs_parent.mkdir(mode=0o700, parents=True, exist_ok=True)
            job_dir = jobs_parent / key
            staged.directory.replace(job_dir)
            _prune_empty_dirs(staged.owner_root / "uploads", storage_root)
            enqueue_job(owner, staged.owner_root, job_dir, key, parse_names(raw_names))
            retained = True
            return {"id": key}, 202
        finally:
            if not retained:
                if job_dir is not None and job_dir.exists():
                    shutil.rmtree(job_dir, ignore_errors=True)
                    _prune_empty_dirs(job_dir.parent, storage_root)
                staged.cleanup(storage_root)

    @app.post("/api/uploads/<upload_id>/abort")
    def abort_upload(upload_id):
        owner = session.get("owner")
        if owner is None:
            abort(403)
        with lock:
            staged = uploads.get(upload_id)
            if staged is not None and is_owner(staged, owner):
                staged.cleanup(storage_root)
                del uploads[upload_id]
        return "", 204

    @app.post("/api/jobs")
    def submit():
        owner = session.get("owner")
        if owner is None:
            abort(403)
        if not app.config["REPORTS_ENABLED"]:
            abort(503, "Live reporting is disabled.")
        from_ssrs = request.is_json
        ssrs_params = None
        if from_ssrs:
            payload = request.get_json(silent=True)
            if not isinstance(payload, dict) or payload.get("source") != "ssrs":
                abort(400, "Expected an xCCB Report Server request.")
            if not ssrs_ready():
                abort(503, "Live xCCB Report Server fetch is unavailable.")
            forum_id = payload.get("forum_id")
            start_date = payload.get("start_date")
            end_date = payload.get("end_date")
            if any(
                val is not None and not isinstance(val, str)
                for val in (forum_id, start_date, end_date)
            ):
                abort(400, "Report Server parameters must be text.")
            try:
                ssrs_params = ssrs_client.parse_request(
                    forum_id=forum_id,
                    start_date=start_date,
                    end_date=end_date,
                )
            except ValueError as exc:
                abort(400, str(exc))
            raw_names = payload.get("names", "")
            if not isinstance(raw_names, str):
                abort(400, "Reviewer names must be text.")
        else:
            upload = request.files.get("workbook")
            if upload is None or not (upload.filename or "").lower().endswith(".xlsx"):
                abort(400, "Choose a Forum Reviewers .xlsx workbook.")
            raw_names = request.form.get("names", "")
        key = secrets.token_hex(16)
        owner_root, job_dir = allocate_user_dir(owner, "jobs", key)
        retained = False
        try:
            source_path = job_dir / "source.xlsx"
            if from_ssrs:
                forum_id, start_date, end_date = ssrs_params
                try:
                    ssrs_client.download_workbook(
                        forum_id,
                        start_date,
                        end_date,
                        source_path,
                        app.config["MAX_CONTENT_LENGTH"],
                    )
                except report_server.WorkbookTooLarge:
                    abort(413, "Report Server workbook exceeds the upload size limit.")
            else:
                upload.save(source_path)
            try:
                validate_upload(source_path, app.config["MAX_EXPANDED_BYTES"])
            except (BadZipFile, ValueError):
                abort(400, UPLOAD_ERROR)
            enqueue_job(
                owner,
                owner_root,
                job_dir,
                key,
                parse_names(raw_names),
            )
            retained = True
            return {"id": key}, 202
        finally:
            if not retained:
                shutil.rmtree(job_dir, ignore_errors=True)
                _prune_empty_dirs(job_dir.parent, storage_root)

    def owned_job(key):
        reap()
        job = jobs.get(key)
        if job is None or not is_owner(job, session.get("owner")):
            abort(404, "This report is unavailable or has expired.")
        return job

    @app.get("/api/jobs/<key>")
    def job_status(key):
        since = request.args.get("revision", type=int)
        doc_offset = max(0, request.args.get("doc_offset", default=0, type=int) or 0)
        wait = _wait_seconds(MAX_JOB_WAIT)
        deadline = perf_counter() + wait
        with lock:
            job = owned_job(key)
            while (
                wait > 0
                and since is not None
                and job.state in ACTIVE_STATES
                and job.revision <= since
                and len(job.documents) <= doc_offset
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
            partial = None
            if job.state in ACTIVE_STATES:
                clamped_offset = min(doc_offset, len(job.documents))
                partial = {
                    "document_headers": DOCUMENT_HEADERS,
                    "manager_headers": MANAGER_HEADERS,
                    "doc_offset": clamped_offset,
                    "doc_total": len(job.documents),
                    "documents": job.documents[clamped_offset:],
                    "managers": sorted(
                        job.managers.values(),
                        key=lambda item: (
                            item[0] == "(Not specified)",
                            str(item[0]).lower(),
                        ),
                    ),
                }
            can_reapply = bool(
                job.state == "complete"
                and app.config["SELF_CONTAINED"]
                and local_credentials_ready()
                and job.source.is_file()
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
                "partial": partial,
                "result": job.result,
                "can_reapply": can_reapply,
                "applied_names": list(job.applied_names),
            }

    @app.post("/api/jobs/<key>/names")
    def reapply_names(key):
        if not app.config["REPORTS_ENABLED"]:
            abort(503, "Live reporting is disabled.")
        if not (app.config["SELF_CONTAINED"] and local_credentials_ready()):
            abort(503, "Fast name updates require self-contained mode.")
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict) or not isinstance(payload.get("names"), str):
            abort(400, "Reviewer names must be text.")
        new_names = parse_names(payload["names"])
        with lock:
            job = owned_job(key)
            if job.state != "complete":
                abort(409, "Wait for the current report to finish before updating names.")
            if job.reapplying:
                abort(409, "Name update is already in progress.")
            if not job.source.is_file():
                abort(409, "Source workbook is no longer available. Process the workbook again.")
            job.reapplying = True
            source_path = job.source
            output_path = job.output
            evidence_dir = job.owner_root / "evidence"
            evidence_dir.mkdir(mode=0o700, parents=True, exist_ok=True)
            next_output = job.directory / f"report-{secrets.token_hex(6)}.xlsx"

        config = app.config["REPORT_CONFIG"] | {
            "reviewer_names": list(new_names),
            "assigned_by_names": list(new_names),
            "action_scope": "document",
            "reuse_evidence": True,
            "live_cache_minutes": max(60, RESULT_SECONDS // 60),
        }
        reader_cls = app.config.get("LOCAL_READER") or WindowsReader
        reader = reader_cls(
            interval=config["request_interval_seconds"],
            transport=config["http_transport"],
        )
        try:
            cache_path = Path(app.config["ORG_CACHE_PATH"])
            cache_path.parent.mkdir(parents=True, exist_ok=True)
            os.environ.setdefault("LOCALAPPDATA", str(cache_path.parent))
            org_cache = OrganizationCache(cache_path)
            report(
                source_path,
                next_output,
                config,
                evidence_dir,
                reader=reader,
                all_dates=True,
                organization_cache=org_cache,
                include_local_paths=False,
            )
            validate_upload(next_output, app.config["MAX_EXPANDED_BYTES"])
            view = report_view(next_output)
            summary_map = {row[0]: row[1] for row in view.get("summary", []) if row}
            cache_hits = int(summary_map.get("Fresh evidence cache hits") or 0)
            live_fetches = int(summary_map.get("Live document fetches") or 0)
            with lock:
                current = jobs.get(key)
                if current is not job or current.state != "complete":
                    next_output.unlink(missing_ok=True)
                    abort(404, "This report is unavailable or has expired.")
                next_output.replace(output_path)
                job.result = view
                job.applied_names = list(new_names)
                job.updated = monotonic()
                job.revision += 1
                lock.notify_all()
            return {
                "result": view,
                "can_reapply": True,
                "applied_names": list(new_names),
                "cache_hits": cache_hits,
                "live_fetches": live_fetches,
            }, 200
        except HTTPException:
            raise
        except Exception as exc:  # noqa: BLE001
            next_output.unlink(missing_ok=True)
            msg = str(exc)
            if "HTTP 401" in msg or "HTTP 403" in msg:
                abort(503, "xCCB authentication failed (HTTP 401/403).")
            abort(500, "Could not update listed names (" + type(exc).__name__ + ").")
        finally:
            close_fn = getattr(reader, "close", None)
            if callable(close_fn):
                close_fn()
            with lock:
                job.reapplying = False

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
        if app.config["MAX_REPORT_BYTES"] is not None:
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
