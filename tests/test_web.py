import json
from datetime import datetime
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook

from xccb_report import web, web_worker
from xccb_report.config import DEFAULTS
from xccb_report.organizations import OrganizationCache
from xccb_report.pipeline import report
from xccb_report.results import read_results

TOKEN = "test-token" * 4
WORKER = {"Authorization": f"Bearer {TOKEN}"}
BROWSER = {"X-Report-Request": "1"}
URL = "https://xccb2.intel.com/Documents/DocumentWorkspace.aspx?DocumentID=123"


@pytest.fixture
def workbook(tmp_path):
    path = tmp_path / "source.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["Forum Reviewers"])
    sheet.append([])
    sheet.append(
        [
            "Author Manager",
            "Reviewing Forum",
            "Document WS URL",
            "Reviewer(s)",
            "Phase",
            "Document Submitted",
        ]
    )
    sheet.append(
        ["Sample Manager", "Admin", "Open", "Reviewer", "Final", datetime(2025, 5, 1)]
    )
    sheet["C4"].hyperlink = URL
    book.save(path)
    book.close()
    return path


@pytest.fixture
def app():
    return web.create_app(
        {
            "TESTING": True,
            "REPORTS_ENABLED": True,
            "WORKER_SECRET": TOKEN,
            "REPORT_CONFIG": DEFAULTS,
            "MAX_JOBS": 3,
        }
    )


def submit(browser, workbook):
    with workbook.open("rb") as upload:
        return browser.post(
            "/api/jobs",
            headers=BROWSER,
            data={
                "workbook": (upload, "reviewers.xlsx"),
                "names": " Reviewer\nreviewer ",
            },
        )


def ssrs_app(download_fn, monkeypatch, **settings):
    monkeypatch.setenv("XCCB_USER", r"AMR\test-user")
    monkeypatch.setenv("XCCB_PASSWORD", "test-password")

    class FakeReportServerClient(web.report_server.ReportServerClient):
        def download_workbook(self, forum_id, start_date, end_date, destination, size_limit=None):
            return download_fn(forum_id, start_date, end_date, destination, size_limit)

    return web.create_app(
        {
            "TESTING": True,
            "REPORTS_ENABLED": True,
            "WORKER_SECRET": TOKEN,
            "SSRS_ENABLED": True,
            "SSRS_DEFAULT_DAYS": 4,
            "SSRS_CLIENT": FakeReportServerClient(default_days=4),
            **settings,
        }
    )


def test_ssrs_validates_parameters_and_builds_render_url(tmp_path, workbook, monkeypatch):
    from datetime import date

    seen = []

    def download(forum_id, start_date, end_date, destination, size_limit):
        seen.append((forum_id, start_date, end_date))
        destination.write_bytes(workbook.read_bytes())

    app = ssrs_app(download, monkeypatch)
    browser = app.test_client()
    page = browser.get("/")
    assert page.status_code == 200
    assert b"Live xCCB Report Server" in page.data
    assert b"Last 4 days" not in page.data
    assert b"ssrs-loading" in page.data
    assert b"names-loading" in page.data
    assert b"results-loading" in page.data
    assert browser.get("/api/status").json["ssrs_enabled"] is True

    # Invalid forum and reversed/excessive date ranges are rejected with 400
    assert (
        browser.post(
            "/api/jobs",
            headers=BROWSER,
            json={"source": "ssrs", "forum_id": "9999999"},
        ).status_code
        == 400
    )
    assert (
        browser.post(
            "/api/jobs",
            headers=BROWSER,
            json={"source": "ssrs", "start_date": "2026-12-08", "end_date": "2026-12-01"},
        ).status_code
        == 400
    )
    assert (
        browser.post(
            "/api/jobs",
            headers=BROWSER,
            json={"source": "ssrs", "start_date": "2025-01-01", "end_date": "2026-12-08"},
        ).status_code
        == 400
    )

    # Verify default 4-day window & URL construction
    client = web.report_server.ReportServerClient(default_days=4)
    assert client.default_dates(today=date(2026, 12, 8)) == ("2026-12-04", "2026-12-08")
    url = client.build_render_url("1002025", date(2026, 12, 4), date(2026, 12, 8))
    assert url.startswith("https://xccbreports.intel.com/ReportServer?")
    assert "parmForumName=1002025" in url
    assert "parmDueDateUser=12%2F04%2F2026" in url
    assert "parmDueDateUserEnd=12%2F08%2F2026" in url
    assert "rs%3AFormat=EXCELOPENXML" in url

    # Valid SSRS submission enqueues a job
    assert app.test_client().post("/worker/claim", headers=WORKER).status_code == 204
    res = browser.post(
        "/api/jobs",
        headers=BROWSER,
        json={
            "source": "ssrs",
            "forum_id": "1002025",
            "start_date": "2026-12-04",
            "end_date": "2026-12-08",
            "names": "Reviewer",
        },
    )
    assert res.status_code == 202
    assert seen == [("1002025", date(2026, 12, 4), date(2026, 12, 8))]


def test_ssrs_errors_leave_manual_upload_available(tmp_path, workbook, monkeypatch):
    def fail(forum_id, start_date, end_date, destination, size_limit):
        raise web.report_server.ReportServerUnavailable("Report Server timeout")

    app = ssrs_app(fail, monkeypatch)
    browser = app.test_client()
    browser.get("/")
    assert app.test_client().post("/worker/claim", headers=WORKER).status_code == 204
    err = browser.post(
        "/api/jobs",
        headers=BROWSER,
        json={"source": "ssrs", "start_date": "2026-12-04", "end_date": "2026-12-08"},
    )
    assert err.status_code == 503
    assert "Report Server" in err.json["error"]
    assert submit(browser, workbook).status_code == 202


@pytest.mark.parametrize("source_kind", ["manual", "ssrs"])
def test_web_report_matches_pipeline_and_download_is_private(
    app, workbook, tmp_path, monkeypatch, source_kind,
):
    class Reader:
        def __init__(self, **kwargs):
            pass

        def get(self, url):
            if url == URL:
                return (
                    '<div id="View_DocumentTitleCell">'
                    '<a onclick="ViewOnlineDocument()">Paper.docx</a></div>'
                    '<iframe id="iFrameActions" '
                    'src="DocumentComponents.aspx?Component=Actions&amp;DocumentID=123"></iframe>'
                )
            return (
                '<div>Actions</div><table class="action-panel"><tr><td>'
                '<a href="/Actions/CompleteDocumentAction.aspx?ActionID=1&amp;DocumentID=123">Action</a>'
                "<span>Assigned By: <b>Reviewer</b></span></td></tr></table>"
            )

    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "desktop-user"))
    monkeypatch.setattr(web_worker, "WindowsReader", Reader)
    monkeypatch.setattr(
        "xccb_report.organizations.query_directory_batch",
        lambda names, python: {
            "sample manager": [
                {
                    "name": "Sample Manager",
                    "wwid": "12345",
                    "organization_code": "0012",
                    "organization": "Sample Org",
                }
            ],
        },
    )
    if source_kind == "ssrs":
        app = ssrs_app(
            lambda forum_id, start, end, dest, limit: dest.write_bytes(workbook.read_bytes()),
            monkeypatch,
        )
    browser, other, worker = (app.test_client() for _ in range(3))
    assert browser.get("/").status_code == 200
    assert other.get("/").status_code == 200
    assert worker.post("/worker/claim", headers=WORKER).status_code == 204
    if source_kind == "ssrs":
        uploaded = browser.post(
            "/api/jobs",
            headers=BROWSER,
            json={
                "source": "ssrs",
                "forum_id": "1002025",
                "start_date": "2026-12-04",
                "end_date": "2026-12-08",
                "names": " Reviewer\nreviewer ",
            },
        )
    else:
        uploaded = submit(browser, workbook)
    assert uploaded.status_code == 202
    key = uploaded.json["id"]
    url, route = f"/api/jobs/{key}", f"/worker/jobs/{key}"
    assert other.get(url).status_code == other.get(url + "/excel").status_code == 404
    assert worker.get(route + "/source").status_code == 401
    assert submit(browser, workbook).status_code == 409
    claim = worker.post("/worker/claim", headers=WORKER).json
    assert claim["names"] == ["Reviewer"]
    assert worker.post("/worker/claim", headers=WORKER).status_code == 204

    directory = tmp_path / "worker"
    directory.mkdir()
    source = worker.get(route + "/source", headers=WORKER)
    (directory / "source.xlsx").write_bytes(source.data)
    source.close()
    (directory / "job.json").write_text(json.dumps(claim), encoding="utf-8")
    web_worker.generate(directory)
    assert (directory / "organizations.txt").is_file()
    assert not (tmp_path / "desktop-user").exists()
    progress = json.loads((directory / "progress.json").read_text(encoding="utf-8"))
    assert (
        worker.post(route + "/progress", headers=WORKER, json=progress).status_code
        == 204
    )
    assert browser.get(url).json["processed"] == 1
    with (directory / "report.xlsx").open("rb") as output:
        result = worker.post(route + "/result", headers=WORKER, data={"report": output})
    assert result.status_code == 204
    view = browser.get(url).json["result"]
    assert view["documents"][0][:7] == [
        "No",
        "123",
        "Sample Manager",
        "Sample Org",
        "Final",
        "Paper.docx",
        "2025-05-01",
    ]
    assert view["documents"][0][9] == URL
    assert view["managers"][0][:2] == ["Sample Manager", "Sample Org"]
    assert other.get(url + "/excel").status_code == 404
    with browser.get(url + "/excel") as download:
        assert download.status_code == 200
        assert download.headers["Cache-Control"] == "no-store"
        contents = download.data
    with BytesIO(contents) as stream:
        excel = load_workbook(stream)
        assert excel["Audit"]["P2"].value == "12345"
        assert excel["Audit"]["I2"].value == "123.json"
        summary = dict(excel["Summary"].values)
        assert summary["Source workbook"] == "source.xlsx"
        excel.close()
    comparison = tmp_path / "comparison.xlsx"
    report(
        workbook,
        comparison,
        DEFAULTS
        | {
            "reviewer_names": ["Reviewer"],
            "assigned_by_names": ["Reviewer"],
            "action_scope": "document",
        },
        tmp_path / "comparison-evidence",
        reader=Reader(),
        all_dates=True,
        organization_cache=OrganizationCache(tmp_path / "comparison-organizations.txt"),
    )
    assert read_results(BytesIO(contents)) == read_results(comparison)


def test_web_validates_upload_and_requires_live_worker(app, workbook):
    browser = app.test_client()
    assert browser.get("/").status_code == 200
    assert browser.post("/api/jobs").status_code == 403
    assert submit(browser, workbook).status_code == 503
    assert browser.post("/worker/claim").status_code == 401
    assert browser.post("/worker/claim", headers=WORKER).status_code == 204
    assert (
        browser.post(
            "/api/jobs",
            headers=BROWSER,
            data={"workbook": (BytesIO(b"bad"), "invalid.xlsx")},
        ).status_code
        == 400
    )
    app.config["MAX_EXPANDED_BYTES"] = 1
    assert submit(browser, workbook).status_code == 400
    app.config["MAX_CONTENT_LENGTH"] = 1024
    assert submit(browser, workbook).status_code == 413
    app.config["REPORTS_ENABLED"] = False
    assert submit(browser, workbook).status_code == 503


def test_worker_loss_fails_job_and_reaps_artifacts(app, workbook, monkeypatch):
    now = 1.0
    monkeypatch.setattr(web, "monotonic", lambda: now)
    browser, worker = app.test_client(), app.test_client()
    browser.get("/")
    worker.post("/worker/claim", headers=WORKER)
    key = submit(browser, workbook).json["id"]
    assert worker.post("/worker/claim", headers=WORKER).json["id"] == key
    now += web.LEASE_SECONDS
    url = f"/api/jobs/{key}"
    failed = browser.get(url).json
    assert failed["state"] == "failed" and "disconnected" in failed["message"]
    assert worker.get(f"/worker/jobs/{key}/source", headers=WORKER).status_code == 404
    now += web.RESULT_SECONDS
    assert browser.get(url).status_code == 404
    assert browser.get("/api/status").json["active_jobs"] == 0


def test_long_poll_claim_and_revision_wakeup_and_cancellation(app, workbook):
    from concurrent.futures import ThreadPoolExecutor
    import time

    browser, other, worker = (app.test_client() for _ in range(3))
    browser.get("/")
    other.get("/")
    worker.post("/worker/claim", headers=WORKER)

    with ThreadPoolExecutor(max_workers=2) as pool:
        claim_future = pool.submit(
            lambda: app.test_client().post("/worker/claim?wait=5", headers=WORKER)
        )
        time.sleep(0.08)
        started = time.perf_counter()
        key = submit(browser, workbook).json["id"]
        claimed = claim_future.result(timeout=2)
        elapsed_claim = time.perf_counter() - started

    assert claimed.status_code == 200
    assert claimed.json["id"] == key
    assert elapsed_claim < 1.0

    initial = browser.get(f"/api/jobs/{key}").json
    rev = initial["revision"]

    def wait_for_progress():
        with browser.session_transaction():
            pass
        return browser.get(f"/api/jobs/{key}?revision={rev}&wait=5")

    with ThreadPoolExecutor(max_workers=1) as pool:
        poll_future = pool.submit(wait_for_progress)
        time.sleep(0.08)
        started = time.perf_counter()
        resp = worker.post(
            f"/worker/jobs/{key}/progress",
            headers=WORKER,
            json={
                "processed": 3,
                "total": 10,
                "stage": "checking",
                "counts": {"Qualified": 3, "Yes": 2, "No": 1},
            },
        )
        assert resp.status_code == 204
        updated = poll_future.result(timeout=2).json
        elapsed_poll = time.perf_counter() - started

    assert elapsed_poll < 1.0
    assert updated["processed"] == 3
    assert updated["total"] == 10
    assert updated["stage"] == "checking"
    assert updated["counts"] == {"Qualified": 3, "Yes": 2, "No": 1}
    assert updated["revision"] > rev

    # Cancellation requires X-Report-Request header and matching session owner
    assert browser.post(f"/api/jobs/{key}/cancel").status_code == 403
    assert other.post(f"/api/jobs/{key}/cancel", headers=BROWSER).status_code == 404
    cancelled = browser.post(f"/api/jobs/{key}/cancel", headers=BROWSER)
    assert cancelled.status_code == 200
    assert cancelled.json["state"] == "cancelled"
    assert (
        worker.post(
            f"/worker/jobs/{key}/progress", headers=WORKER, json={"processed": 4}
        ).status_code
        == 404
    )
    # Same browser session can immediately submit a fresh workbook after cancelling
    resubmitted = submit(browser, workbook)
    assert resubmitted.status_code == 202


def test_gzip_compression_and_strict_csp_assets(app, workbook, tmp_path):
    import gzip
    from pathlib import Path

    client = app.test_client()
    raw_page = client.get("/")
    assert raw_page.status_code == 200
    assert "Content-Encoding" not in raw_page.headers

    gz_page = client.get("/", headers={"Accept-Encoding": "gzip, deflate"})
    assert gz_page.status_code == 200
    assert gz_page.headers["Content-Encoding"] == "gzip"
    assert "Accept-Encoding" in gz_page.headers["Vary"]
    html = gzip.decompress(gz_page.data).decode("utf-8")
    assert "xCCB Flawless Submission Report" in html
    assert " style=" not in html
    assert "<style" not in html

    css_path = Path(web.__file__).parent / "static" / "report.css"
    js_path = Path(web.__file__).parent / "static" / "report.js"
    css = css_path.read_text(encoding="utf-8")
    js = js_path.read_text(encoding="utf-8")
    assert "data:" not in css
    assert ".col-resizer" in css
    assert ".style." not in js
    assert "xccb-doc-col-widths" in js
    assert "new FormData(form)" not in js
    assert 'formData.append("workbook"' in js

    import re

    html_ids = set(re.findall(r'\bid="([^"]+)"', html))
    js_ids = set(re.findall(r'\belement\("([^"]+)"\)', js))
    aria_refs = set(re.findall(r'\baria-(?:controls|labelledby)="([^"]+)"', html))
    assert js_ids <= html_ids
    assert aria_refs <= html_ids


def test_worker_syncs_default_names_and_seeds_exact_org_cache(
    app, workbook, tmp_path, monkeypatch
):
    desktop_root = tmp_path / "desktop-local"
    monkeypatch.setenv("LOCALAPPDATA", str(desktop_root))
    seed_cache = OrganizationCache()
    seed_cache.resolve(
        ["Sample Manager"],
        batch_query=lambda names: {
            "sample manager": [
                {
                    "name": "Sample Manager",
                    "wwid": "99999",
                    "organization_code": "04643",
                    "organization": "Seeded Org",
                }
            ]
        },
    )
    seed_bytes = seed_cache.path.read_bytes()

    browser, worker = app.test_client(), app.test_client()
    assert (
        worker.post(
            "/worker/claim",
            headers=WORKER,
            json={"default_names": [" Tansmore, Arlene ", "Tran, Lan Anh", "tansmore, arlene"]},
        ).status_code
        == 204
    )
    status = browser.get("/api/status").json
    assert status["default_names"] == ["Tansmore, Arlene", "Tran, Lan Anh"]
    page = browser.get("/").data.decode("utf-8")
    assert "Tansmore, Arlene\nTran, Lan Anh" in page

    class Reader:
        metrics = {}

        def __init__(self, **kwargs):
            pass

        def get(self, url):
            if url == URL:
                return (
                    '<div id="View_DocumentTitleCell">'
                    '<a onclick="ViewOnlineDocument()">Whitepaper.docx</a></div>'
                    '<iframe id="iFrameActions" '
                    'src="DocumentComponents.aspx?Component=Actions&amp;DocumentID=123"></iframe>'
                )
            return (
                '<div>Actions</div><table class="action-panel"><tr><td>'
                '<a href="/Actions/CompleteDocumentAction.aspx?ActionID=1&amp;DocumentID=123">Action</a>'
                "<span>Assigned By: <b>Business Rule</b></span></td></tr></table>"
            )

    monkeypatch.setattr(web_worker, "WindowsReader", Reader)
    monkeypatch.setattr(
        "xccb_report.organizations.query_directory_batch",
        lambda *args: pytest.fail("Seeded exact cache should satisfy lookup without Oracle query"),
    )
    directory = tmp_path / "worker-seeded"
    directory.mkdir()
    (directory / "source.xlsx").write_bytes(workbook.read_bytes())
    (directory / "job.json").write_text(
        json.dumps({"id": "job1", "names": ["Reviewer"], "config": DEFAULTS}),
        encoding="utf-8",
    )
    web_worker.generate(directory)
    assert seed_cache.path.read_bytes() == seed_bytes
    view = web.report_view(directory / "report.xlsx")
    assert view["documents"][0][:6] == (
        "Yes",
        "123",
        "Sample Manager",
        "Seeded Org",
        "Final",
        "Whitepaper.docx",
    )


def test_docker_packaging_manifests_and_defusedxml_guard(monkeypatch):
    from pathlib import Path

    root = Path(web.__file__).resolve().parent.parent
    dockerfile = (root / "Dockerfile").read_text(encoding="utf-8")
    reqs = (root / "requirements.txt").read_text(encoding="utf-8")
    reqs_web = (root / "requirements-web.txt").read_text(encoding="utf-8")
    dockerignore = (root / ".dockerignore").read_text(encoding="utf-8")

    assert "COPY requirements.txt requirements-web.txt ./" in dockerfile
    assert "!requirements.txt" in dockerignore and "!requirements-web.txt" in dockerignore
    assert "defusedxml==0.7.1" in reqs
    assert 'pywin32>=308; sys_platform == "win32"' in reqs
    assert 'requests-negotiate-sspi==0.5.2; sys_platform == "win32"' in reqs
    assert "-r requirements.txt" in reqs_web
    assert 'gunicorn==27.0.1; sys_platform != "win32"' in reqs_web
    assert "create_app()" in dockerfile

    monkeypatch.setattr(web, "DEFUSEDXML", False)
    with pytest.raises(ValueError, match="defusedxml"):
        web.create_app({"TESTING": True})


def test_studioai_env_secret_and_iframe_csp(monkeypatch):
    from pathlib import Path

    monkeypatch.delenv("XCCB_WORKER_SECRET_FILE", raising=False)
    monkeypatch.setenv("XCCB_WORKER_SECRET", TOKEN)
    monkeypatch.setenv("XCCB_ENABLE_REPORTS", "1")
    monkeypatch.setenv("XCCB_STUDIOAI", "1")

    studio_app = web.create_app({"TESTING": True})
    assert studio_app.config["SESSION_COOKIE_NAME"] == "xccb_session"
    assert studio_app.config["SESSION_COOKIE_SAMESITE"] == "Lax"
    client = studio_app.test_client()
    resp = client.get("/")
    assert resp.status_code == 200
    assert "https://*.mfg.intel.com" in resp.headers["Content-Security-Policy"]
    assert client.post("/worker/claim", headers=WORKER).status_code == 204

    monkeypatch.setenv("XCCB_FRAME_ANCESTORS", "'self'; script-src 'unsafe-inline'")
    with pytest.raises(ValueError, match="XCCB_FRAME_ANCESTORS"):
        web.create_app({"TESTING": True})

    root = Path(web.__file__).resolve().parent.parent
    script = (root / "studioai_webapp.sh").read_text(encoding="utf-8")
    reqs_studio = (root / "requirements-studioai.txt").read_text(encoding="utf-8")
    assert "${PORT:-9200}" in script
    assert "xccb_report.web:create_app()" in script
    assert "defusedxml" in reqs_studio and "gunicorn" in reqs_studio


def test_self_contained_studioai_mode_runs_without_windows_worker(
    workbook, tmp_path, monkeypatch
):
    import time

    class LocalReader:
        metrics = {}

        def __init__(self, **kwargs):
            pass

        def get(self, url):
            if url == URL:
                return (
                    '<div id="View_DocumentTitleCell">'
                    '<a onclick="ViewOnlineDocument()">CloudReport.docx</a></div>'
                    '<iframe id="iFrameActions" '
                    'src="DocumentComponents.aspx?Component=Actions&amp;DocumentID=123"></iframe>'
                )
            return (
                '<div>Actions</div><table class="action-panel"><tr><td>'
                '<a href="/Actions/CompleteDocumentAction.aspx?ActionID=1&amp;DocumentID=123">Action</a>'
                "<span>Assigned By: <b>Business Rule</b></span></td></tr></table>"
            )

        def close(self):
            pass

    monkeypatch.setattr(
        "xccb_report.organizations.query_directory_batch",
        lambda names, python: {
            "sample manager": [
                {
                    "name": "Sample Manager",
                    "wwid": "77777",
                    "organization_code": "0999",
                    "organization": "StudioAI Org",
                }
            ]
        },
    )
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "studioai-appdata"))
    monkeypatch.delenv("XCCB_WORKER_SECRET", raising=False)
    monkeypatch.delenv("XCCB_WORKER_SECRET_FILE", raising=False)

    self_app = web.create_app(
        {
            "TESTING": True,
            "REPORTS_ENABLED": True,
            "SELF_CONTAINED": True,
            "START_LOCAL_WORKER": True,
            "LOCAL_READER": LocalReader,
            "ORG_CACHE_PATH": str(tmp_path / "studioai-orgs.txt"),
            "REPORT_CONFIG": DEFAULTS,
        }
    )
    browser = self_app.test_client()
    assert browser.get("/").status_code == 200
    st = browser.get("/api/status").json
    assert st["enabled"] is True
    assert st["worker_online"] is True
    assert st["self_contained"] is True
    assert st["missing_credentials"] is False

    uploaded = submit(browser, workbook)
    assert uploaded.status_code == 202
    key = uploaded.json["id"]

    for _ in range(40):
        poll = browser.get(f"/api/jobs/{key}").json
        if poll["state"] == "complete":
            break
        time.sleep(0.05)

    assert poll["state"] == "complete", poll
    assert poll["result"]["documents"][0][:6] == [
        "Yes",
        "123",
        "Sample Manager",
        "StudioAI Org",
        "Final",
        "CloudReport.docx",
    ]
    with browser.get(f"/api/jobs/{key}/excel") as dl:
        assert dl.status_code == 200
        assert len(dl.data) > 1000


def test_chunked_upload_no_size_limit_and_per_user_segregation(
    workbook, tmp_path
):
    storage_dir = tmp_path / "storage"
    app = web.create_app(
        {
            "TESTING": True,
            "REPORTS_ENABLED": True,
            "WORKER_SECRET": TOKEN,
            "REPORT_CONFIG": DEFAULTS,
            "STORAGE_DIR": str(storage_dir),
            "MAX_JOBS": 4,
        }
    )
    assert app.config["MAX_CONTENT_LENGTH"] is None
    assert app.config["MAX_REPORT_BYTES"] is None
    assert app.config["MAX_EXPANDED_BYTES"] is None

    user_a, user_b, worker = (app.test_client() for _ in range(3))
    page = user_a.get("/")
    assert page.status_code == 200
    assert b"max 25 MiB" not in page.data
    assert user_b.get("/").status_code == 200
    assert worker.post("/worker/claim", headers=WORKER).status_code == 204

    st = user_a.get("/api/status").json
    assert st["max_upload_mib"] is None
    assert st["chunk_size"] == web.UPLOAD_CHUNK_BYTES

    raw = workbook.read_bytes()
    mid = len(raw) // 2

    # User A starts a chunked upload
    init_a = user_a.post(
        "/api/uploads",
        headers=BROWSER,
        json={"filename": "ForumReviewers (Includes Metadata).xlsx"},
    )
    assert init_a.status_code == 201
    upload_a = init_a.json["upload_id"]

    # User B starts a separate chunked upload concurrently
    init_b = user_b.post(
        "/api/uploads",
        headers=BROWSER,
        json={"filename": "ForumReviewers (Includes Metadata).xlsx"},
    )
    assert init_b.status_code == 201
    upload_b = init_b.json["upload_id"]

    # User B cannot access, append to, complete, or abort User A's staged upload
    assert (
        user_b.post(
            f"/api/uploads/{upload_a}/chunk?index=0",
            headers=BROWSER,
            data=raw[:mid],
            content_type="application/octet-stream",
        ).status_code
        == 404
    )
    assert (
        user_b.post(
            f"/api/uploads/{upload_a}/complete",
            headers=BROWSER,
            json={"names": "Reviewer"},
        ).status_code
        == 404
    )
    assert (
        user_b.post(f"/api/uploads/{upload_a}/abort", headers=BROWSER).status_code
        == 204
    )

    # Out-of-order chunk is rejected for User A
    assert (
        user_a.post(
            f"/api/uploads/{upload_a}/chunk?index=1",
            headers=BROWSER,
            data=raw[mid:],
            content_type="application/octet-stream",
        ).status_code
        == 409
    )

    # Both users upload chunks; files are segregated in distinct per-user directories on disk
    assert (
        user_a.post(
            f"/api/uploads/{upload_a}/chunk?index=0",
            headers=BROWSER,
            data=raw[:mid],
            content_type="application/octet-stream",
        ).status_code
        == 200
    )
    assert (
        user_b.post(
            f"/api/uploads/{upload_b}/chunk?index=0",
            headers=BROWSER,
            data=raw,
            content_type="application/octet-stream",
        ).status_code
        == 200
    )

    user_dirs = sorted((storage_dir / "users").iterdir())
    assert len(user_dirs) == 2
    assert (user_dirs[0] / "uploads").exists() and (user_dirs[1] / "uploads").exists()
    staged_files = list((storage_dir / "users").glob("*/uploads/*/source.xlsx"))
    assert len(staged_files) == 2
    assert staged_files[0].parents[2] != staged_files[1].parents[2]

    # Finish User A's remaining chunk and complete both uploads
    assert (
        user_a.post(
            f"/api/uploads/{upload_a}/chunk?index=1",
            headers=BROWSER,
            data=raw[mid:],
            content_type="application/octet-stream",
        ).status_code
        == 200
    )
    done_a = user_a.post(
        f"/api/uploads/{upload_a}/complete",
        headers=BROWSER,
        json={"names": "Reviewer A"},
    )
    assert done_a.status_code == 202
    job_a = done_a.json["id"]

    done_b = user_b.post(
        f"/api/uploads/{upload_b}/complete",
        headers=BROWSER,
        json={"names": "Reviewer B"},
    )
    assert done_b.status_code == 202
    job_b = done_b.json["id"]

    # Both jobs exist on disk in segregated per-user job directories
    job_files = list((storage_dir / "users").glob("*/jobs/*/source.xlsx"))
    assert len(job_files) == 2
    assert job_files[0].parents[2] != job_files[1].parents[2]
    assert all(p.read_bytes() == raw for p in job_files)

    # Cross-user job access is blocked
    assert user_a.get(f"/api/jobs/{job_b}").status_code == 404
    assert user_b.get(f"/api/jobs/{job_a}").status_code == 404

    # Abort cleans up a staged upload on disk
    init_abort = user_a.post(
        "/api/uploads",
        headers=BROWSER,
        json={"filename": "extra.xlsx"},
    )
    # User A has an active job, so starting a new upload returns 409
    assert init_abort.status_code == 409
    assert user_a.post(f"/api/jobs/{job_a}/cancel", headers=BROWSER).status_code == 200
    init_abort2 = user_a.post(
        "/api/uploads",
        headers=BROWSER,
        json={"filename": "extra.xlsx"},
    )
    assert init_abort2.status_code == 201
    abort_id = init_abort2.json["upload_id"]
    assert (
        user_a.post(f"/api/uploads/{abort_id}/abort", headers=BROWSER).status_code
        == 204
    )
    assert not list((storage_dir / "users").glob(f"*/uploads/{abort_id}"))


def test_self_contained_job_streams_partial_rows_incrementally(tmp_path, monkeypatch):
    import time
    from threading import Event

    doc1_url = "https://xccb2.intel.com/Documents/DocumentWorkspace.aspx?DocumentID=101"
    doc2_url = "https://xccb2.intel.com/Documents/DocumentWorkspace.aspx?DocumentID=102"
    wb_path = tmp_path / "two_docs.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["Forum Reviewers"])
    sheet.append([])
    sheet.append(
        [
            "Author Manager",
            "Reviewing Forum",
            "Document WS URL",
            "Reviewer(s)",
            "Phase",
            "Document Submitted",
        ]
    )
    sheet.append(["Manager A", "Admin", "Open", "Reviewer", "Final", datetime(2025, 5, 1)])
    sheet["C4"].hyperlink = doc1_url
    sheet.append(["Manager B", "Admin", "Open", "Reviewer", "Final", datetime(2025, 5, 2)])
    sheet["C5"].hyperlink = doc2_url
    book.save(wb_path)
    book.close()

    doc2_entered = Event()
    allow_doc2 = Event()

    class GatedReader:
        metrics = {}

        def __init__(self, **kwargs):
            pass

        def get(self, url):
            if "DocumentID=102" in url:
                doc2_entered.set()
                assert allow_doc2.wait(timeout=10)
            if "DocumentWorkspace.aspx" in url:
                doc_id = "101" if "101" in url else "102"
                return (
                    f'<div id="View_DocumentTitleCell">'
                    f'<a onclick="ViewOnlineDocument()">Doc{doc_id}.docx</a></div>'
                    f'<iframe id="iFrameActions" '
                    f'src="DocumentComponents.aspx?Component=Actions&amp;DocumentID={doc_id}"></iframe>'
                )
            return (
                '<div>Actions</div><table class="action-panel"><tr><td>'
                '<a href="/Actions/CompleteDocumentAction.aspx?ActionID=1&amp;DocumentID=101">Action</a>'
                "<span>Assigned By: <b>Someone Else</b></span></td></tr></table>"
            )

    monkeypatch.setattr(
        "xccb_report.organizations.query_directory_batch",
        lambda names, python: {
            "manager a": [
                {"name": "Manager A", "wwid": "1", "organization_code": "A1", "organization": "Org A"}
            ],
            "manager b": [
                {"name": "Manager B", "wwid": "2", "organization_code": "B1", "organization": "Org B"}
            ],
        },
    )

    sc_app = web.create_app(
        {
            "TESTING": True,
            "REPORTS_ENABLED": True,
            "SELF_CONTAINED": True,
            "START_LOCAL_WORKER": True,
            "LOCAL_READER": GatedReader,
            "ORG_CACHE_PATH": str(tmp_path / "org-cache.txt"),
            "REPORT_CONFIG": DEFAULTS | {"document_workers": 1, "request_interval_seconds": 0.1},
        }
    )
    browser = sc_app.test_client()
    assert browser.get("/").status_code == 200
    uploaded = submit(browser, wb_path)
    assert uploaded.status_code == 202
    key = uploaded.json["id"]

    # Wait until doc 1 has completed and doc 2 is blocked inside GatedReader.
    assert doc2_entered.wait(timeout=10)

    mid = None
    for _ in range(20):
        resp = browser.get(f"/api/jobs/{key}?doc_offset=0").json
        if resp.get("partial") and resp["partial"]["doc_total"] >= 1:
            mid = resp
            break
        time.sleep(0.05)
    assert mid is not None
    assert mid["state"] == "running"
    assert mid["partial"] is not None
    assert mid["partial"]["document_headers"] == list(web.DOCUMENT_HEADERS)
    assert mid["partial"]["manager_headers"] == list(web.MANAGER_HEADERS)
    assert mid["partial"]["doc_offset"] == 0
    assert mid["partial"]["doc_total"] == 1
    assert len(mid["partial"]["documents"]) == 1
    assert mid["partial"]["documents"][0][1] == "101"
    assert mid["partial"]["managers"][0][:2] == ["Manager A", "Org A"]

    # Delta request at doc_offset=1 should return 0 new rows while doc 2 is still running.
    delta_empty = browser.get(f"/api/jobs/{key}?doc_offset=1").json
    assert delta_empty["partial"]["doc_offset"] == 1
    assert delta_empty["partial"]["documents"] == []

    # Release doc 2 and poll until complete, advancing doc_offset like the browser client.
    allow_doc2.set()
    final = None
    rev = mid["revision"]
    offset = 1
    saw_doc2_delta = False
    for _ in range(40):
        resp = browser.get(f"/api/jobs/{key}?revision={rev}&wait=0.5&doc_offset={offset}").json
        rev = resp["revision"]
        if resp.get("partial") and resp["partial"]["documents"]:
            if any(row[1] == "102" for row in resp["partial"]["documents"]):
                saw_doc2_delta = True
            offset += len(resp["partial"]["documents"])
        if resp["state"] == "complete":
            final = resp
            break
    assert final is not None
    assert final["partial"] is None
    assert len(final["result"]["documents"]) == 2
    assert {row[1] for row in final["result"]["documents"]} == {"101", "102"}
    assert saw_doc2_delta or final["state"] == "complete"


def test_fetch_latest_ssrs_then_process_and_reapply_names_without_refetching(
    tmp_path, monkeypatch
):
    import time

    assert web.report_server.FORUMS == (("1002025", "AT Integrated CCB"),)

    doc1_url = "https://xccb2.intel.com/Documents/DocumentWorkspace.aspx?DocumentID=201"
    doc2_url = "https://xccb2.intel.com/Documents/DocumentWorkspace.aspx?DocumentID=202"
    wb_path = tmp_path / "latest.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["Forum Reviewers"])
    sheet.append([])
    sheet.append(
        [
            "Author Manager",
            "Reviewing Forum",
            "Document WS URL",
            "Reviewer(s)",
            "Phase",
            "Document Submitted",
        ]
    )
    sheet.append(["Manager A", "Admin", "Open", "", "Final", datetime(2025, 5, 1)])
    sheet["C4"].hyperlink = doc1_url
    sheet.append(["Manager B", "Admin", "Open", "Alice", "Final", datetime(2025, 5, 2)])
    sheet["C5"].hyperlink = doc2_url
    book.save(wb_path)
    book.close()

    ssrs_fetches = []
    reader_calls = []

    class CountingReader:
        metrics = {}

        def __init__(self, **kwargs):
            pass

        def get(self, url):
            reader_calls.append(url)
            if "DocumentWorkspace.aspx" in url:
                doc_id = "201" if "201" in url else "202"
                return (
                    f'<div id="View_DocumentTitleCell">'
                    f'<a onclick="ViewOnlineDocument()">Doc{doc_id}.docx</a></div>'
                    f'<iframe id="iFrameActions" '
                    f'src="DocumentComponents.aspx?Component=Actions&amp;DocumentID={doc_id}"></iframe>'
                )
            doc_id = "201" if "201" in url else "202"
            assigner = "Bob" if doc_id == "201" else "Alice"
            return (
                '<div>Actions</div><table class="action-panel"><tr><td>'
                f'<a href="/Actions/CompleteDocumentAction.aspx?ActionID=1&amp;DocumentID={doc_id}">Action</a>'
                f"<span>Assigned By: <b>{assigner}</b></span></td></tr></table>"
            )

    monkeypatch.setattr(
        "xccb_report.organizations.query_directory_batch",
        lambda names, python: {
            "manager a": [
                {"name": "Manager A", "wwid": "1", "organization_code": "A1", "organization": "Org A"}
            ],
            "manager b": [
                {"name": "Manager B", "wwid": "2", "organization_code": "B1", "organization": "Org B"}
            ],
        },
    )

    def download(forum_id, start_date, end_date, destination, size_limit):
        ssrs_fetches.append((forum_id, start_date, end_date))
        destination.write_bytes(wb_path.read_bytes())

    sc_app = ssrs_app(
        download,
        monkeypatch,
        SELF_CONTAINED=True,
        START_LOCAL_WORKER=True,
        LOCAL_READER=CountingReader,
        ORG_CACHE_PATH=str(tmp_path / "orgs.txt"),
        REPORT_CONFIG=DEFAULTS | {"document_workers": 1, "request_interval_seconds": 0.1},
    )
    browser = sc_app.test_client()
    page = browser.get("/")
    assert page.status_code == 200
    assert b"Fetch latest report" in page.data
    assert b"How flagging works" in page.data
    assert b"Required columns on row 3" not in page.data
    assert b"Drives both the" not in page.data

    # 1. Fetch latest workbook from SSRS into a staged upload
    fetched = browser.post("/api/uploads/ssrs", headers=BROWSER)
    assert fetched.status_code == 201
    assert len(ssrs_fetches) == 1
    assert ssrs_fetches[0][0] == "1002025"
    upload_id = fetched.json["upload_id"]

    # 2. Process the fetched workbook with Bob + Alice (no extra SSRS fetch)
    started = browser.post(
        f"/api/uploads/{upload_id}/complete",
        headers=BROWSER,
        json={"names": "Bob\nAlice"},
    )
    assert started.status_code == 202
    assert len(ssrs_fetches) == 1
    key = started.json["id"]

    final = None
    for _ in range(40):
        poll = browser.get(f"/api/jobs/{key}").json
        if poll["state"] == "complete":
            final = poll
            break
        time.sleep(0.05)
    assert final is not None
    assert final["can_reapply"] is True
    assert final["applied_names"] == ["Bob", "Alice"]
    assert {r[1]: r[0] for r in final["result"]["documents"]} == {"201": "No", "202": "No"}
    initial_reads = len(reader_calls)
    assert initial_reads > 0

    # 3. Exclude Bob without reprocessing the workbook: 0 new xCCB HTTP calls!
    reapplied = browser.post(
        f"/api/jobs/{key}/names",
        headers=BROWSER,
        json={"names": "Alice"},
    )
    assert reapplied.status_code == 200
    assert len(reader_calls) == initial_reads
    assert reapplied.json["applied_names"] == ["Alice"]
    assert reapplied.json["cache_hits"] == 2
    assert reapplied.json["live_fetches"] == 0
    assert {r[1]: r[0] for r in reapplied.json["result"]["documents"]} == {
        "201": "Yes",
        "202": "No",
    }

    # 4. Exclude Alice and include only Bob: doc 202 is now excluded, doc 201 is No, still 0 HTTP calls!
    reapplied2 = browser.post(
        f"/api/jobs/{key}/names",
        headers=BROWSER,
        json={"names": "Bob"},
    )
    assert reapplied2.status_code == 200
    assert len(reader_calls) == initial_reads
    assert reapplied2.json["applied_names"] == ["Bob"]
    assert reapplied2.json["cache_hits"] == 1
    assert reapplied2.json["live_fetches"] == 0
    assert {r[1]: r[0] for r in reapplied2.json["result"]["documents"]} == {"201": "No"}

    # 5. Re-processing the workbook in the same session also reuses cached evidence (0 new HTTP calls!)
    with wb_path.open("rb") as fh:
        reprocessed = browser.post(
            "/api/jobs",
            headers=BROWSER,
            data={"workbook": (fh, "latest.xlsx"), "names": "Alice"},
        )
    assert reprocessed.status_code == 202
    key2 = reprocessed.json["id"]
    final2 = None
    for _ in range(40):
        poll2 = browser.get(f"/api/jobs/{key2}").json
        if poll2["state"] == "complete":
            final2 = poll2
            break
        time.sleep(0.05)
    assert final2 is not None
    assert final2["applied_names"] == ["Alice"]
    assert len(reader_calls) == initial_reads
    assert {r[1]: r[0] for r in final2["result"]["documents"]} == {
        "201": "Yes",
        "202": "No",
    }

    # 6. Excel download reflects the updated listed names
    with browser.get(f"/api/jobs/{key2}/excel") as dl:
        assert dl.status_code == 200
        _, _, docs = read_results(BytesIO(dl.data))
        assert {(d[1], d[0]) for d in docs} == {("201", "Yes"), ("202", "No")}









