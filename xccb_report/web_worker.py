"""Run live web reports as the signed-in Windows user."""

import argparse
import json
import logging
import os
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
from urllib.parse import urlsplit

import requests
from openpyxl import DEFUSEDXML

from .config import load_config, load_preferences
from .evidence import write_json
from .organizations import OrganizationCache, user_directory
from .pipeline import report
from .site import WindowsReader

POLL_SECONDS = 0.5
CLAIM_WAIT_SECONDS = 20
HEARTBEAT_SECONDS = 15.0
RETRY_SECONDS = 3.0
logger = logging.getLogger(__name__)


class _JobCancelled(Exception):
    """Raised when the web service indicates the running job was cancelled."""


def _safe_write_progress(path, payload):
    try:
        write_json(path, payload)
        return True
    except PermissionError:
        # Windows can deny replacement while the parent process reads the prior count.
        return False


def _default_reviewer_names():
    try:
        if Path("config.json").is_file():
            return list(load_config("config.json")["reviewer_names"])
        return list(
            load_preferences(Path("reviewer_names.txt")).get("reviewer_names") or []
        )
    except (OSError, ValueError):
        return []


def _seed_organization_cache(target):
    source = user_directory() / "author_manager_organizations_exact.txt"
    try:
        if source.is_file():
            OrganizationCache(source)
            shutil.copyfile(source, target)
    except (OSError, ValueError):
        pass
    return OrganizationCache(target)


def generate(directory):
    job = json.loads((directory / "job.json").read_text(encoding="utf-8"))
    config = job["config"] | {
        "reviewer_names": job["names"],
        "assigned_by_names": job["names"],
        "action_scope": "document",
        "reuse_evidence": False,
    }
    progress_file = directory / "progress.json"
    total_qualified = 0
    last_update = 0.0
    wrote_document = False

    def write_progress(stage, counts=None):
        processed = int(counts.get("Qualified", 0)) if counts else 0
        return _safe_write_progress(
            progress_file,
            {
                "processed": processed,
                "total": max(total_qualified, processed),
                "stage": stage,
                "counts": {key: int(val) for key, val in counts.items()}
                if counts
                else {},
            },
        )

    def org_progress(message):
        if isinstance(message, str) and message.startswith(
            "Organization lookup warning:"
        ):
            logger.warning("%s", message)
        write_progress("organizations")

    def stage_ready(qualified_total, _unique_documents):
        nonlocal total_qualified
        total_qualified = int(qualified_total)
        write_progress("checking")

    def progress(counts, _group, document):
        nonlocal last_update, wrote_document
        now = monotonic()
        if document is not None and (not wrote_document or now - last_update >= 0.4):
            if write_progress("checking", counts):
                wrote_document = True
                last_update = now

    reader = WindowsReader(
        interval=config["request_interval_seconds"],
        transport=config["http_transport"],
    )
    counts = report(
        directory / "source.xlsx",
        directory / "report.xlsx",
        config,
        directory / "evidence",
        reader=reader,
        all_dates=True,
        on_progress=progress,
        on_stage=stage_ready,
        on_organization_progress=org_progress,
        organization_cache=_seed_organization_cache(directory / "organizations.txt"),
        include_local_paths=False,
    )
    if not write_progress("complete", counts):
        sleep(0.05)
        write_progress("complete", counts)


def call(
    client, base, method, route, *, timeout=(5, 20), cancel_on_404=False, **kwargs
):
    response = client.request(
        method,
        base + route,
        allow_redirects=False,
        timeout=timeout,
        **kwargs,
    )
    if cancel_on_404 and response.status_code == 404:
        response.close()
        raise _JobCancelled
    if not 200 <= response.status_code < 300:
        response.close()
        raise requests.HTTPError("Worker request rejected", response=response)
    return response


def run_job(client, base, job):
    route = "/worker/jobs/" + job["id"]
    deadline = monotonic() + job["timeout"]
    with TemporaryDirectory(prefix="xccb-worker-") as scratch:
        directory = Path(scratch)
        with (
            call(
                client, base, "GET", route + "/source", cancel_on_404=True, stream=True
            ) as response,
            (directory / "source.xlsx").open("wb") as source,
        ):
            shutil.copyfileobj(response.raw, source)
        write_json(directory / "job.json", job)
        progress_path = directory / "progress.json"
        last_mtime = None
        last_payload = {"processed": 0}
        last_sent = 0.0
        with subprocess.Popen(
            [
                sys.executable,
                "-m",
                "xccb_report.web_worker",
                "--generate",
                str(directory),
            ],
        ) as process:
            try:
                while process.poll() is None:
                    remaining = deadline - monotonic()
                    if remaining <= 0:
                        raise TimeoutError("Report timed out")
                    try:
                        process.wait(timeout=min(POLL_SECONDS, remaining))
                    except subprocess.TimeoutExpired:
                        changed = False
                        try:
                            stat = progress_path.stat()
                            if stat.st_mtime_ns != last_mtime:
                                last_payload = json.loads(
                                    progress_path.read_text(encoding="utf-8")
                                )
                                last_mtime = stat.st_mtime_ns
                                changed = True
                        except (OSError, ValueError):
                            pass
                        now = monotonic()
                        if changed or now - last_sent >= HEARTBEAT_SECONDS:
                            try:
                                call(
                                    client,
                                    base,
                                    "POST",
                                    route + "/progress",
                                    cancel_on_404=True,
                                    json=last_payload,
                                ).close()
                                last_sent = now
                            except (requests.ConnectionError, requests.Timeout):
                                continue
            finally:
                if process.poll() is None:
                    process.kill()
                    process.wait()
            if process.returncode:
                raise ValueError("Report generation failed")
        with (directory / "report.xlsx").open("rb") as result:
            call(
                client,
                base,
                "POST",
                route + "/result",
                timeout=(5, 60),
                cancel_on_404=True,
                files={"report": result},
            ).close()


def serve(base, token, *, studioai_token=""):
    with requests.Session() as client:
        client.headers["Authorization"] = "Bearer " + token
        if studioai_token:
            client.headers["Cnvrg-Api-Key"] = studioai_token
        while True:
            try:
                with call(
                    client,
                    base,
                    "POST",
                    f"/worker/claim?wait={CLAIM_WAIT_SECONDS}",
                    timeout=(5, CLAIM_WAIT_SECONDS + 10),
                    json={"default_names": _default_reviewer_names()},
                ) as response:
                    job = response.json() if response.status_code == 200 else None
            except requests.RequestException as exc:
                logger.warning(
                    "Worker could not poll for a report (%s)", type(exc).__name__
                )
                sleep(RETRY_SECONDS)
            else:
                if job is not None:
                    try:
                        run_job(client, base, job)
                    except _JobCancelled:
                        logger.info("Report job cancelled by user")
                    except (OSError, ValueError, requests.RequestException) as exc:
                        logger.warning("Report job failed (%s)", type(exc).__name__)
                        try:
                            call(
                                client,
                                base,
                                "POST",
                                f"/worker/jobs/{job['id']}/failed",
                            ).close()
                        except requests.RequestException:
                            logger.warning(
                                "Could not return job failure to the web service"
                            )
                    continue


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--generate", type=Path, help=argparse.SUPPRESS)
    options = parser.parse_args()
    if os.name != "nt":
        parser.error("The live report worker requires the signed-in Windows session.")
    if not DEFUSEDXML:
        parser.error("Install defusedxml and enable hardened workbook XML parsing.")
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    if options.generate is not None:
        try:
            generate(options.generate)
        except Exception as exc:  # noqa: BLE001 - the child must exit without logging report data.
            logger.error("Report generation failed (%s)", type(exc).__name__)
            return 1
        return 0
    base = os.getenv("XCCB_WEB_URL", "").rstrip("/")
    location = urlsplit(base)
    if (
        location.scheme != "https"
        or not location.hostname
        or location.username
        or location.password
        or location.query
        or location.fragment
        or ".." in location.path.split("/")
    ):
        parser.error("Set XCCB_WEB_URL to the HTTPS URL of the report app.")
    secret_file = os.getenv("XCCB_WORKER_SECRET_FILE")
    if secret_file:
        token = Path(secret_file).read_text(encoding="utf-8-sig").strip()
    else:
        token = os.getenv("XCCB_WORKER_SECRET", "").strip()
    if not token:
        parser.error(
            "Set XCCB_WORKER_SECRET_FILE or XCCB_WORKER_SECRET to the worker token."
        )
    if len(token) < 32:
        parser.error("The worker token must be at least 32 characters.")
    studioai_token = os.getenv("XCCB_STUDIOAI_TOKEN", "").strip()
    try:
        serve(base, token, studioai_token=studioai_token)
    except KeyboardInterrupt:
        return 0
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
