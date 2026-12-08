"""Windows-integrated, GET-only access to the observed xCCB HTML pages."""

from datetime import datetime, timezone
import base64
import hashlib
import json
import logging
import os
from pathlib import Path
import re
import socket
import ssl
import struct
import subprocess
from threading import Lock, local
import time
from urllib.parse import parse_qs, urljoin, urlparse

from bs4 import BeautifulSoup, Comment
import requests
from requests.adapters import HTTPAdapter
from requests.auth import AuthBase

from .actions import workspace_identity
from .evidence import inspect_saved, write_json

_SHA384_OIDS = {
    bytes.fromhex("2a864886f70d01010c"),  # sha384WithRSAEncryption
    bytes.fromhex("2a8648ce3d040303"),  # ecdsa-with-SHA384
}
_SHA512_OIDS = {
    bytes.fromhex("2a864886f70d01010d"),  # sha512WithRSAEncryption
    bytes.fromhex("2a8648ce3d040304"),  # ecdsa-with-SHA512
}

PS_GET = r"""
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
try {
  $r = Invoke-WebRequest -Uri $env:XCCB_READ_URL -UseDefaultCredentials -UseBasicParsing -TimeoutSec 25 -MaximumRedirection 0
  @{status=[int]$r.StatusCode; url=$r.BaseResponse.ResponseUri.AbsoluteUri; html=$r.Content} | ConvertTo-Json -Compress
} catch {
  $status = 0
  if ($_.Exception.Response) { $status = [int]$_.Exception.Response.StatusCode }
  @{status=$status; url=$env:XCCB_READ_URL; html=''} | ConvertTo-Json -Compress
}
"""


def _der_read_tlv(data, offset):
    tag = data[offset]
    length = data[offset + 1]
    pos = offset + 2
    if length & 0x80:
        nbytes = length & 0x7F
        length = int.from_bytes(data[pos : pos + nbytes], "big")
        pos += nbytes
    return tag, pos, length


def _cert_cbt_digest(der_bytes):
    """Compute RFC 5929 section 4.1 tls-server-end-point certificate digest."""
    try:
        tag, pos, _ = _der_read_tlv(der_bytes, 0)
        if tag == 0x30:
            _, tbs_pos, tbs_len = _der_read_tlv(der_bytes, pos)
            alg_tag, alg_pos, _ = _der_read_tlv(der_bytes, tbs_pos + tbs_len)
            if alg_tag == 0x30:
                oid_tag, oid_pos, oid_len = _der_read_tlv(der_bytes, alg_pos)
                if oid_tag == 0x06:
                    oid = bytes(der_bytes[oid_pos : oid_pos + oid_len])
                    if oid in _SHA384_OIDS:
                        return hashlib.sha384(der_bytes).digest()
                    if oid in _SHA512_OIDS:
                        return hashlib.sha512(der_bytes).digest()
    except (IndexError, ValueError):
        pass
    return hashlib.sha256(der_bytes).digest()


class WindowsTrustAdapter(HTTPAdapter):
    def __init__(self, *, verify_ssl=True):
        if verify_ssl:
            ca_bundle = os.getenv("REQUESTS_CA_BUNDLE") or os.getenv("SSL_CERT_FILE")
            self.context = ssl.create_default_context(
                cafile=ca_bundle if ca_bundle and Path(ca_bundle).is_file() else None
            )
        else:
            self.context = ssl._create_unverified_context()
        super().__init__(max_retries=0)

    def build_connection_pool_key_attributes(self, request, verify, cert=None):
        host, options = super().build_connection_pool_key_attributes(
            request, verify, cert
        )
        options["ssl_context"] = self.context
        return host, options

    def build_response(self, req, resp):
        response = super().build_response(req, resp)
        peercert = getattr(resp, "peercert", None)
        if peercert is None:
            conn = getattr(resp, "_connection", None)
            sock = getattr(conn, "sock", None)
            if sock is not None and hasattr(sock, "getpeercert"):
                try:
                    peercert = sock.getpeercert(binary_form=True)
                except (AttributeError, ValueError, ssl.SSLError, OSError):
                    peercert = None
        response.peercert = peercert
        return response


class _SspiNegotiateAuth(AuthBase):
    """Windows SSPI Negotiate/NTLM auth compatible with urllib3 2.x and EPA channel bindings."""

    def __init__(self):
        self._host = None

    def _spn(self, url):
        if self._host is None:
            host = urlparse(url).hostname or ""
            try:
                canon = socket.getaddrinfo(host, None, 0, 0, 0, socket.AI_CANONNAME)[0][
                    3
                ]
                if canon:
                    host = canon
            except OSError:
                pass
            self._host = host
        return f"HTTP/{self._host}"

    def _channel_binding_buffer(self, win32security, sspicon, max_token, peercert):
        if not peercert:
            return None
        appdata = b"tls-server-end-point:" + _cert_cbt_digest(peercert)
        buf = win32security.PySecBufferType(max_token, sspicon.SECBUFFER_CHANNEL_BINDINGS)
        buf.Buffer = struct.pack(
            f"<IIIIIIII{len(appdata)}s", 0, 0, 0, 0, 0, 0, len(appdata), 32, appdata
        )
        return buf

    def _authenticate(self, response, scheme, args):
        import pywintypes
        import sspi
        import sspicon
        import win32security

        try:
            pkg_info = win32security.QuerySecurityPackageInfo(scheme)
            client = sspi.ClientAuth(scheme, targetspn=self._spn(response.request.url))
            peercert = getattr(response, "peercert", None)
            sec_buffer = win32security.PySecBufferDescType()
            cbt = self._channel_binding_buffer(
                win32security, sspicon, pkg_info["MaxToken"], peercert
            )
            if cbt is not None:
                sec_buffer.append(cbt)
            _, auth = client.authorize(sec_buffer)
        except pywintypes.error as exc:
            logging.debug("SSPI %s initial token unavailable: %s", scheme, exc)
            return None

        response.content
        response.raw.release_conn()
        req = response.request.copy()
        if response.headers.get("set-cookie"):
            req.headers["Cookie"] = response.headers["set-cookie"]
        req.headers["Authorization"] = (
            f"{scheme} {base64.b64encode(auth[0].Buffer).decode('ascii')}"
        )
        response2 = response.connection.send(req, **(dict(args, stream=False)))
        if response2.status_code != 401:
            response2.history.append(response)
            return response2

        match = re.search(
            rf"\b{re.escape(scheme)}\s+([A-Za-z0-9+/=]+)",
            response2.headers.get("WWW-Authenticate", ""),
            re.I,
        )
        if not match:
            response2.history.append(response)
            return response2

        try:
            peercert2 = getattr(response2, "peercert", None) or peercert
            sec_buffer2 = win32security.PySecBufferDescType()
            cbt2 = self._channel_binding_buffer(
                win32security, sspicon, pkg_info["MaxToken"], peercert2
            )
            if cbt2 is not None:
                sec_buffer2.append(cbt2)
            token_buf = win32security.PySecBufferType(
                pkg_info["MaxToken"], sspicon.SECBUFFER_TOKEN
            )
            token_buf.Buffer = base64.b64decode(match.group(1))
            sec_buffer2.append(token_buf)
            _, auth2 = client.authorize(sec_buffer2)
        except (pywintypes.error, ValueError) as exc:
            logging.debug("SSPI %s challenge response failed: %s", scheme, exc)
            response2.history.append(response)
            return response2

        response2.content
        response2.raw.release_conn()
        req2 = response2.request.copy()
        if response2.headers.get("set-cookie"):
            req2.headers["Cookie"] = response2.headers["set-cookie"]
        req2.headers["Authorization"] = (
            f"{scheme} {base64.b64encode(auth2[0].Buffer).decode('ascii')}"
        )
        response3 = response2.connection.send(req2, **args)
        response3.history.extend((response, response2))
        return response3

    def _response_hook(self, response, **kwargs):
        if response.status_code != 401 or "Authorization" in response.request.headers:
            return response
        current = response
        for scheme in ("Negotiate", "NTLM"):
            offered = current.headers.get("WWW-Authenticate", "")
            if scheme.lower() not in offered.lower():
                continue
            updated = self._authenticate(current, scheme, kwargs)
            if updated is not None:
                if updated.status_code != 401:
                    return updated
                current = updated
        return current

    def __call__(self, request):
        request.headers["Connection"] = "Keep-Alive"
        request.register_hook("response", self._response_hook)
        return request


class _CredentialSpnegoAuth(AuthBase):
    """Cross-platform SPNEGO/NTLM auth with RFC 5929 tls-server-end-point CBT for Linux containers."""

    def __init__(self, username, password):
        self.username = username
        self.password = password

    def _cbt(self, spnego, peercert):
        if not peercert:
            return None
        return spnego.channel_bindings.GssChannelBindings(
            application_data=b"tls-server-end-point:" + _cert_cbt_digest(peercert)
        )

    def _authenticate(self, response, scheme, protocol, args):
        import spnego

        host = urlparse(response.request.url).hostname or ""
        peercert = getattr(response, "peercert", None)
        try:
            ctx = spnego.client(
                username=self.username,
                password=self.password,
                hostname=host,
                service="HTTP",
                channel_bindings=self._cbt(spnego, peercert),
                protocol=protocol,
            )
            out_token = ctx.step()
        except Exception as exc:  # noqa: BLE001
            logging.debug("SPNEGO %s (%s) initial step failed: %s", scheme, protocol, exc)
            return None
        if not out_token:
            return None

        response.content
        response.raw.release_conn()
        req = response.request.copy()
        if response.headers.get("set-cookie"):
            req.headers["Cookie"] = response.headers["set-cookie"]
        req.headers["Authorization"] = (
            f"{scheme} {base64.b64encode(out_token).decode('ascii')}"
        )
        response2 = response.connection.send(req, **(dict(args, stream=False)))
        if response2.status_code != 401:
            response2.history.append(response)
            return response2

        match = re.search(
            rf"\b{re.escape(scheme)}\s+([A-Za-z0-9+/=]+)",
            response2.headers.get("WWW-Authenticate", ""),
            re.I,
        )
        if not match:
            response2.history.append(response)
            return response2

        try:
            out_token2 = ctx.step(base64.b64decode(match.group(1)))
        except Exception as exc:  # noqa: BLE001
            logging.debug("SPNEGO %s (%s) challenge step failed: %s", scheme, protocol, exc)
            response2.history.append(response)
            return response2
        if not out_token2:
            response2.history.append(response)
            return response2

        response2.content
        response2.raw.release_conn()
        req2 = response2.request.copy()
        if response2.headers.get("set-cookie"):
            req2.headers["Cookie"] = response2.headers["set-cookie"]
        req2.headers["Authorization"] = (
            f"{scheme} {base64.b64encode(out_token2).decode('ascii')}"
        )
        response3 = response2.connection.send(req2, **args)
        response3.history.extend((response, response2))
        return response3

    def _response_hook(self, response, **kwargs):
        if response.status_code != 401 or "Authorization" in response.request.headers:
            return response
        current = response
        candidates = (
            ("NTLM", "ntlm"),
            ("Negotiate", "ntlm"),
            ("Negotiate", "negotiate"),
        )
        for scheme, protocol in candidates:
            offered = current.headers.get("WWW-Authenticate", "")
            if scheme.lower() not in offered.lower():
                continue
            updated = self._authenticate(current, scheme, protocol, kwargs)
            if updated is not None:
                if updated.status_code != 401:
                    return updated
                current = updated
        return current

    def __call__(self, request):
        request.headers["Connection"] = "Keep-Alive"
        request.register_hook("response", self._response_hook)
        return request


def _build_credential_auth(username, password):
    domain_user = username.strip()
    if "\\" not in domain_user and "@" not in domain_user:
        domain = os.getenv("XCCB_DOMAIN", "AMR").strip() or "AMR"
        domain_user = f"{domain}\\{domain_user}"
    try:
        import spnego  # noqa: F401

        return _CredentialSpnegoAuth(domain_user, password)
    except ImportError:
        from requests_ntlm import HttpNtlmAuth

        return HttpNtlmAuth(domain_user, password, send_cbt=True)


def create_ntlm_session(username="", password="", *, verify_ssl=None):
    session = requests.Session()
    if verify_ssl is None:
        verify_ssl = os.getenv("XCCB_SSL_VERIFY", "1").strip() != "0"
    user = (username or "").strip()
    if user and password:
        session.trust_env = False
        session.auth = _build_credential_auth(user, password)
    elif os.name == "nt":
        from requests_negotiate_sspi import HttpNegotiateAuth

        auth = HttpNegotiateAuth()
        if isinstance(auth, AuthBase):
            auth = _SspiNegotiateAuth()
        session.auth = auth
    else:
        raise OSError("Windows Integrated Authentication requires Windows or explicit credentials")
    session.mount("https://", WindowsTrustAdapter(verify_ssl=verify_ssl))
    return session


class WindowsReader:
    def __init__(
        self,
        interval=1.0,
        attempts=2,
        cancel=None,
        transport="session",
        *,
        username=None,
        password=None,
    ):
        if transport not in {"session", "powershell"}:
            raise ValueError("Unknown HTTP transport")
        self.interval, self.attempts, self.last = max(0.1, interval), attempts, 0.0
        self.lock = Lock()
        self.cancel = cancel
        self.transport = transport
        self.username = (
            username if username is not None else os.getenv("XCCB_USER", "")
        ).strip()
        self.password = (
            password if password is not None else os.getenv("XCCB_PASSWORD", "")
        )
        self.local = local()
        self.sessions = []
        self.metrics = {"requests": 0, "throttle_seconds": 0.0, "http_seconds": 0.0}

    def _has_explicit_credentials(self):
        return bool(self.username and self.password)

    def close(self):
        for session in self.sessions:
            session.close()
        self.sessions.clear()
        self.local = local()

    def _powershell_get(self, url):
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", PS_GET],
            env=dict(os.environ, XCCB_READ_URL=url),
            capture_output=True,
            timeout=35,
            encoding="utf-8",
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        if result.returncode:
            raise OSError("Windows HTTP reader failed")
        return json.loads(result.stdout.lstrip("\ufeff"))

    def _request(self, url):
        if self.transport == "powershell" and os.name == "nt":
            return self._powershell_get(url)
        if not hasattr(self.local, "session"):
            session = create_ntlm_session(self.username, self.password)
            self.local.session = session
            with self.lock:
                self.sessions.append(session)
        with self.local.session.get(url, allow_redirects=False, timeout=(10, 25)) as response:
            if (
                response.status_code == 401
                and isinstance(response, requests.Response)
                and os.name == "nt"
                and not self._has_explicit_credentials()
            ):
                logging.debug(
                    "Session SSPI returned HTTP 401 for %s; retrying with PowerShell reader",
                    url,
                )
                return self._powershell_get(url)
            return {
                "status": response.status_code,
                "url": response.url,
                "html": response.text,
            }

    def check_cancel(self):
        if self.cancel is not None and self.cancel.is_set():
            raise OSError("Stopped by user")

    def get(self, url):
        if os.name != "nt" and not self._has_explicit_credentials():
            raise OSError("Windows Integrated Authentication requires Windows")
        parsed = urlparse(url)
        if parsed.scheme != "https" or parsed.netloc != "xccb2.intel.com":
            raise ValueError("Only the approved HTTPS xCCB host is permitted")
        for attempt in range(self.attempts):
            self.check_cancel()
            waiting = time.monotonic()
            with self.lock:
                time.sleep(max(0, self.interval - (time.monotonic() - self.last)))
                self.last = time.monotonic()
                self.metrics["throttle_seconds"] += self.last - waiting
                self.metrics["requests"] += 1
            self.check_cancel()
            started = time.monotonic()
            try:
                response = self._request(url)
                status = response["status"]
            except (subprocess.TimeoutExpired, json.JSONDecodeError, requests.RequestException):
                status = 0
            finally:
                elapsed = time.monotonic() - started
                with self.lock:
                    self.metrics["http_seconds"] += elapsed
                logging.debug("xCCB request attempt %s: %.3fs", attempt + 1, elapsed)
            if status == 200:
                final = urlparse(response["url"])
                if final.scheme != "https" or final.netloc != "xccb2.intel.com":
                    raise OSError("Unexpected authentication redirect")
                return response["html"]
            if status in {401, 403}:
                raise OSError(f"Windows authentication/access failed (HTTP {status})")
            if status not in {0, 429, 502, 503, 504} or attempt == self.attempts - 1:
                raise OSError(f"xCCB GET failed (HTTP {status})")
            time.sleep(2**attempt)


def sanitized(node):
    for hidden in node.find_all(["script", "style", "input", "head"]):
        hidden.decompose()
    for comment in node.find_all(string=lambda value: isinstance(value, Comment)):
        comment.extract()
    for form in node.find_all("form"):
        form.unwrap()
    for tag in [node, *node.find_all(True)]:
        tag.attrs = {
            k: v
            for k, v in tag.attrs.items()
            if k in {"id", "class", "href", "title", "rowspan", "colspan"}
        }
    return str(node)


def capture(reader, url, directory):
    doc_id, canonical = workspace_identity(url)
    workspace = BeautifulSoup(reader.get(canonical), "html.parser")
    titles = {
        " ".join(link.get_text(" ", strip=True).split())
        for link in workspace.select(
            '[id$="_DocumentTitleCell"] a[onclick*="ViewOnlineDocument("]'
        )
        if link.get_text(strip=True)
    }
    document_title = next(iter(titles)) if len(titles) == 1 else ""
    frames = workspace.find_all("iframe", id="iFrameActions")
    if len(frames) != 1:
        page = " ".join(workspace.get_text(" ").split())
        if "Document not found" in page:
            deleted = re.search(r"deleted by .+? on [0-9/]+ [0-9:]+ [AP]M", page)
            raise ValueError(
                f"Document deleted on xCCB ({deleted.group(0)})"
                if deleted
                else "Document not found on xCCB"
            )
        raise ValueError(
            "Workspace Actions iframe missing; possible authentication or loading failure"
        )
    frame_url = urljoin(canonical, frames[0].attrs.get("src", ""))
    parsed = urlparse(frame_url)
    query = parse_qs(parsed.query)
    if (
        parsed.scheme != "https"
        or parsed.netloc != "xccb2.intel.com"
        or parsed.path.casefold() != "/documents/documentcomponents.aspx"
        or query.get("Component") != ["Actions"]
        or query.get("DocumentID") != [doc_id]
    ):
        raise ValueError("Unexpected Actions iframe route or document identity")
    # Complete HTTP response body is received before parsing; no browser timing heuristic.
    frame = BeautifulSoup(reader.get(frame_url), "html.parser")
    title_node = workspace.new_tag("div", id="xccb-document-title")
    title_node.string = document_title
    clean = str(title_node) + sanitized(frame.body or frame)
    directory = Path(directory).resolve()
    directory.mkdir(parents=True, exist_ok=True)
    source = directory / f"{doc_id}.html"
    source.write_text(clean, encoding="utf-8")
    result = inspect_saved(source, canonical)
    # A full live GET of the document's own Actions iframe is the whole-document listing.
    result |= {
        "frame_url": frame_url,
        "captured_at": datetime.now(timezone.utc).isoformat(),
        "kind": "live-html-get",
        "scope": "document",
        "complete": not result["parse_errors"],
        "validated_by": "Live xCCB capture",
        "validation_notes": f"GET {frame_url}",
    }
    write_json(directory / f"{doc_id}.json", result)
    return result
