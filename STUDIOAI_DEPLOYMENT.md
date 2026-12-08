# Host xCCB Report on Intel StudioAI (100% Self-Contained)

The **xCCB Flawless Submission Report** web app runs **100% self-contained inside Intel Foundry StudioAI** (`f25prod`) — **no external Windows PC, no `web_worker.py`, and no `XCCB_WORKER_SECRET` required**.

---

## Live Production URLs

- **Live Internal Website**:
  https://studioai-job-webapp-phnfsdqzwuzb15pgey2x-generic.oa.fd1.studioai.rf3prod.mfg.intel.com/
- **Health Check (`200 OK`)**:
  https://studioai-job-webapp-phnfsdqzwuzb15pgey2x-generic.oa.fd1.studioai.rf3prod.mfg.intel.com/healthz
- **API Status (`enabled: true, self_contained: true, worker_online: true`)**:
  https://studioai-job-webapp-phnfsdqzwuzb15pgey2x-generic.oa.fd1.studioai.rf3prod.mfg.intel.com/api/status
- **StudioAI Webapp Console**:
  https://app.cp.studioai.rf3prod.mfg.intel.com/f25prod/projects/xccb-flawless-submission-check/webapps/phnfsdqzwuzb15pgey2x
- **Linked GitHub Mfg Repo**:
  https://mfg-github.mfg.intel.com/yeuchuan/xccb-flawless-submission-check (`main`)

---

## How Self-Contained Mode Works

- **Web UI & In-Process Job Runner**: [web.py](xccb_report/web.py) (`XCCB_SELF_CONTAINED=1`) processes uploaded `.xlsx` workbooks directly inside the StudioAI Linux pod with no workbook size cap. Files larger than 512 KiB are uploaded automatically in chunks to stay under StudioAI's reverse-proxy per-request limit, and every user's staged uploads, workbooks, evidence, and reports are segregated in per-session directories.
- **Linux xCCB Auth (`xccb2.intel.com`)**: [site.py](xccb_report/site.py) authenticates over direct corporate HTTPS using SPNEGO/NTLMv2 + RFC 5929 `tls-server-end-point` Channel Binding (`XCCB_USER` + `XCCB_PASSWORD` from StudioAI Secrets).
- **Linux HR Org/WWID Lookup (`ATHRDS_WORKER`)**: [organization_worker.py](xccb_report/organization_worker.py) queries `EMPLOYEE_HRDS` directly via StudioAI's pre-installed `PyUber` (with `oracledb` / `datasyncx` fallback), automatically reusing `XCCB_USER` and `XCCB_PASSWORD` unless `XCCB_ORACLE_USER` / `XCCB_ORACLE_PASSWORD` are set.

- **Live xCCB Report Server Fetch (`xccbreports.intel.com`)**: [report_server.py](xccb_report/report_server.py) downloads `/xCCB Reports/ForumReviewers (Includes Metadata)` directly as `EXCELOPENXML` over HTTPS using the same `XCCB_USER` and `XCCB_PASSWORD` SPNEGO/NTLMv2 auth as `xccb2.intel.com`. Defaults to **AT Integrated CCB** and the **last 4 days** (`XCCB_SSRS_DEFAULT_DAYS=4`), works 24/7 with no Power Automate flow, no On-Premises Data Gateway, no SMB TCP 445, and no Windows PC online. Manual `.xlsx` upload remains available as an override.

---

## StudioAI Settings (`xccb-flawless-submission-check`)

1. **Project Secrets (`/settings#secrets`)**:
   - `XCCB_USER` = `AMR\<idsid>` (or Intel service/faceless account with xCCB read access)
   - `XCCB_PASSWORD` = matching domain password

2. **Project Environment Variables (`/settings#env`)**:
   - `XCCB_STUDIOAI=1`
   - `XCCB_SELF_CONTAINED=1`
   - `XCCB_ENABLE_REPORTS=1`
   - `XCCB_REPORT_CONFIG=config.example.json`
   - `XCCB_SSRS_DEFAULT_DAYS=4` *(optional, defaults to `4`)*

3. **Generic Webapp (`/webapps/new?webapp=generic`)**:
   - **Title**: `xccb-flawless-submission-report`
   - **Compute**: `OfflineAnalyticsFD1.x-small`
   - **Image**: *(blank -> `quickstart:latest`)*
   - **Command**: `bash -c 'python3 bootstrap_xccb.py || python3 /studioai/project/bootstrap_xccb.py'` for the existing bundled release. For a full source checkout, use `bash studioai_webapp.sh`.
   - **Network Access**: `Public` (Intel intranet users open URL directly with zero setup)
