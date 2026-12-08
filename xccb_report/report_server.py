"""Fetch ForumReviewers (Includes Metadata) directly from the xCCB SSRS Report Server."""

from datetime import date, datetime, timedelta
from urllib.parse import quote, urlencode, urlparse
from zoneinfo import ZoneInfo

from .site import create_ntlm_session

REPORT_SERVER_HOST = "xccbreports.intel.com"
REPORT_PATH = "/xCCB Reports/ForumReviewers (Includes Metadata)"
DEFAULT_FORUM_ID = "1002025"
FORUMS = (
    ("1002025", "AT Integrated CCB"),
    ("1000093", "ATM BGA Net Comm P CCB"),
    ("1000068", "ATM CPU P CCB"),
    ("1000083", "ATM FCBGA P CCB"),
    ("1001219", "ATM P CCB"),
    ("1004097", "Mfg CICD CCB"),
)
FORUM_IDS = frozenset(forum_id for forum_id, _ in FORUMS)
ALL_STATUS_IDS = (
    "1000005",  # Approved
    "1000007",  # Pending
    "1000011",  # Rejected
    "1000023",  # Acknowledged
    "1000026",  # Awaiting Review
    "1000027",  # Cancelled
    "1000030",  # Withdrawn
    "1000033",  # Template
)
DEFAULT_LOOKBACK_DAYS = 4
MAX_RANGE_DAYS = 366
REPORT_TIMEZONE = ZoneInfo("Asia/Kuala_Lumpur")


class ReportServerUnavailable(Exception):
    """The xCCB Report Server could not be reached or failed to render the workbook."""


class WorkbookTooLarge(Exception):
    """The rendered workbook exceeds the configured upload size limit."""


class ReportServerClient:
    def __init__(
        self,
        username="",
        password="",
        *,
        default_days=DEFAULT_LOOKBACK_DAYS,
        timeout=(15, 120),
    ):
        self.username = (username or "").strip()
        self.password = password or ""
        self.default_days = max(1, min(int(default_days), MAX_RANGE_DAYS))
        self.timeout = timeout

    def default_dates(self, today=None):
        end = today or datetime.now(REPORT_TIMEZONE).date()
        start = end - timedelta(days=self.default_days)
        return start.isoformat(), end.isoformat()

    def parse_request(self, forum_id=None, start_date=None, end_date=None, *, today=None):
        default_start, default_end = self.default_dates(today=today)
        forum = (forum_id or DEFAULT_FORUM_ID).strip()
        if forum not in FORUM_IDS:
            raise ValueError("Choose a valid CCB forum.")
        raw_start = (start_date or default_start).strip()
        raw_end = (end_date or default_end).strip()
        try:
            start = date.fromisoformat(raw_start)
            end = date.fromisoformat(raw_end)
        except ValueError as exc:
            raise ValueError("Choose valid start and end dates (YYYY-MM-DD).") from exc
        if start > end:
            raise ValueError("Start date must be on or before the end date.")
        if (end - start).days > MAX_RANGE_DAYS:
            raise ValueError(f"Date range cannot exceed {MAX_RANGE_DAYS} days.")
        return forum, start, end

    def build_render_url(self, forum_id, start_date, end_date):
        params = [("parmForumName", forum_id)]
        params.extend(("parmDocumentStatusName", sid) for sid in ALL_STATUS_IDS)
        params.append(("parmDueDateUser", start_date.strftime("%m/%d/%Y")))
        params.append(("parmDueDateUserEnd", end_date.strftime("%m/%d/%Y")))
        params.append(("rs:Command", "Render"))
        params.append(("rs:Format", "EXCELOPENXML"))
        encoded_path = quote(REPORT_PATH, safe="/")
        url = f"https://{REPORT_SERVER_HOST}/ReportServer?{encoded_path}&{urlencode(params)}"
        parsed = urlparse(url)
        if parsed.scheme != "https" or parsed.netloc != REPORT_SERVER_HOST:
            raise ValueError("Only the approved HTTPS xCCB Report Server host is permitted.")
        return url

    def _create_session(self):
        try:
            return create_ntlm_session(self.username, self.password)
        except OSError as exc:
            raise ReportServerUnavailable("The StudioAI account credentials are missing.") from exc

    def download_workbook(self, forum_id, start_date, end_date, destination, size_limit=None):
        url = self.build_render_url(forum_id, start_date, end_date)
        session = self._create_session()
        try:
            with session.get(
                url,
                allow_redirects=False,
                stream=True,
                timeout=self.timeout,
            ) as response:
                if response.status_code in {401, 403}:
                    raise ReportServerUnavailable(
                        f"Report Server authentication failed (HTTP {response.status_code})."
                    )
                if response.status_code != 200:
                    raise ReportServerUnavailable(
                        f"Report Server returned HTTP {response.status_code}."
                    )
                size = 0
                first_chunk = True
                with destination.open("wb") as output:
                    for chunk in response.iter_content(chunk_size=512 * 1024):
                        if not chunk:
                            continue
                        if first_chunk:
                            first_chunk = False
                            if not chunk.startswith(b"PK"):
                                raise ReportServerUnavailable(
                                    "Report Server did not return a valid Excel workbook."
                                )
                        size += len(chunk)
                        if size_limit is not None and size > size_limit:
                            raise WorkbookTooLarge
                        output.write(chunk)
                if first_chunk:
                    raise ReportServerUnavailable("Report Server returned an empty workbook.")
        except (WorkbookTooLarge, ReportServerUnavailable):
            raise
        except Exception as exc:
            raise ReportServerUnavailable("Could not download workbook from xCCB Report Server.") from exc
        finally:
            session.close()
