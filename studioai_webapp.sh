#!/usr/bin/env bash
set -euo pipefail

cd "${STUDIOAI_PROJECT_DIR:-/studioai/project}"

python3 -m pip install --no-cache-dir -r requirements-studioai.txt || {
  grep -v '^pyspnego' requirements-studioai.txt > /tmp/reqs-base.txt
  python3 -m pip install --no-cache-dir -r /tmp/reqs-base.txt
  python3 -m pip install --no-cache-dir requests-ntlm || true
}
python3 -m pip install --no-cache-dir oracledb || true

export XCCB_STUDIOAI="${XCCB_STUDIOAI:-1}"
export XCCB_SELF_CONTAINED="${XCCB_SELF_CONTAINED:-1}"
export XCCB_ENABLE_REPORTS="${XCCB_ENABLE_REPORTS:-1}"
export XCCB_REPORT_CONFIG="${XCCB_REPORT_CONFIG:-config.example.json}"

python3 -c "from openpyxl import DEFUSEDXML; assert DEFUSEDXML; from zoneinfo import ZoneInfo; ZoneInfo('Asia/Kuala_Lumpur'); import bs4, flask, gunicorn; from xccb_report.web import create_app; create_app()"

exec python3 -m gunicorn \
  --bind "0.0.0.0:${PORT:-9200}" \
  --workers 1 \
  --threads 16 \
  --timeout 120 \
  "xccb_report.web:create_app()"
