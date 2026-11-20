# xCCB Flawless Submission reporting

Python pipeline for loading the Forum Reviewers workbook, filtering submission rows, reading Actions through Windows Integrated Authentication, and producing an auditable Excel report. xCCB access uses GET requests; organization lookup uses read-only DataSyncX HR queries. No live records, report subscriptions, or deployments are modified.

## Setup and execution

Python 3.10+ on Windows, with access to the corporate network and xCCB under the account running the job:

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python -m pip install pytest
Copy-Item config.example.json config.json
```

Beautiful Soup handles HTML parsing and serialization with Python's built-in `html.parser`; openpyxl handles Excel. No browser runtime is required.

The selection rules are: Reviewing Forum contains `admin`; Reviewer(s) is blank or contains at least one listed reviewer name; and Phase does not contain `WLA` or `LSI modification`. Is FYI? does not restrict eligibility. Admin-forum rows are deduplicated by `DocumentID`, retaining the row with the latest `Activity Start Date`. Result and manager counts use retained rows; skipped duplicate rows are recorded in Audit. Reports default to the current Malaysia month; use `--all-dates` to process all submission dates. Reviewer matching uses substring containment, not exact identities or a required separator. Blank or whitespace-only Reviewer(s) cells qualify, including when the reviewer list is empty; nonblank cells still require a listed name. All other phases are accepted, including blank phase cells. Text comparisons ignore case and surrounding/repeated whitespace. All submission filtering, including deduplication and optional organization selection, lives in `xccb_report/filtering.py`. All organizations are included by default. Eligibility completes before organization lookup, and only qualified managers are queried. Qualifying rows are grouped by Author Manager; missing managers are retained as `(Not specified)`.

One **listed names** list drives both checks: nonblank Reviewer(s) must contain a listed name, and any Action whose `Assigned By` exactly matches a listed name makes the row `No`. Names live in `reviewer_names` in the per-user JSON settings file (`%LOCALAPPDATA%\xCCB_Report\settings.json`). They override both name lists in config.json when present, including an explicitly empty list. An existing `reviewer_names.txt` is imported once only when JSON names are absent; subsequent saves and reloads use JSON, and no TXT file is created. Both checks normalize case and whitespace; commas are part of names. Duplicate editor lines are collapsed without changing the first spelling. `action_scope` remains `unconfirmed` until whole-document Actions history is approved. Submission/phase-specific scopes are not implemented. Legacy `reviewer_separator`, `manager_organizations`, `allowed_organizations`, and `phases` settings are ignored with a warning.

Run from the folder containing `config.json`. Supply the source workbook and a new output filename. Add `--live` to capture fresh Actions for each unique qualifying document in `outputs/evidence`; omit it to use previously captured evidence:

```powershell
.\.venv\Scripts\python -m xccb_report 'ForumReviewers (Includes Metadata).xlsx' outputs\Flawless_Submission.xlsx --live
```

There are no subcommands or configuration/output-path flags. `--live` is the only operational option; `--help` shows usage.

## Internal web application

The hosted version uses Docker Compose for the browser app and a worker on a signed-in corporate Windows PC for live xCCB and DataSyncX access. See the [deployment runbook](WEB_DEPLOYMENT.md) for setup, redeployment and launch checks.

## Private organization lookup and settings

Each Windows user owns independent files under their own `%LOCALAPPDATA%\xCCB_Report` (normally `C:\Users\<user>\AppData\Local\xCCB_Report`):

- `author_manager_organizations_exact.txt`: successful exact-full-name HR mappings only, UTF-8 TSV with a header. Standard CSV quoting applies with TAB as delimiter: fields containing tabs, newlines or quotes are double-quoted and embedded quotes doubled. Do not edit it as an unquoted split-on-tab format. The older `author_manager_organizations.txt` is left untouched for compatibility with older app versions; its alias/confirmed mappings are not trusted as exact matches. The first run rechecks eligible names and writes the new cache.
- `settings.json`: stores `reviewer_names` and organization settings (`organization_python` interpreter path). Older `organization_codes` are preserved but ignored by default reports. Unknown settings are preserved when saving.
- Adjacent `.lock` files coordinate writers. Do not delete these while any instance is running. Writes use unique temporary files, flush to disk, then atomically replace the destination. Cache updates reload and merge under the lock; a conflicting change to the same manager is reported instead of silently overwritten. Settings changes use last-writer-wins for the selected codes, preserving other settings keys.

The cache header, in order, is:

```text
display_name<TAB>lookup_name<TAB>wwid<TAB>organization_code<TAB>organization<TAB>looked_up_utc<TAB>identity_confirmed<TAB>matched_name
```

`<TAB>` above denotes an actual tab character. `display_name` retains the workbook spelling; `lookup_name` uses casefolding and collapsed whitespace. `wwid` and `organization_code` are strings. `looked_up_utc` is the last successful timezone-aware ISO timestamp. `identity_confirmed` is retained for format compatibility and is `no` for automatic matches. `matched_name` records the full HR name and must normalize to the requested name; only these verified exact-name entries are reused. The reader also accepts the older seven-column header, but requires revalidation before using those mappings in batch reports. No passwords, tokens or other credentials are written here or to settings. These are private local files, not a shared or distributed directory snapshot; do not copy them between users. Protect them as employee data using your normal Windows profile permissions and approved storage policy.

Successful exact-name mappings load on startup and are reused on later reports without queries. Missing normalized names are deduplicated across eligible rows and queried together. Rows excluded by the reviewer, date, forum or phase rules do not trigger directory queries; Audit labels these as not looked up rather than as lookup failures. Zero exact matches or multiple distinct matching WWIDs remain unresolved without prompting. To update an employee's organization, clearing or editing cached lines reruns the exact-match check for eligible managers; other cached entries stay intact. A refresh with no unique exact match does not fall back to a previously selected identity. Edits must retain the exact header and all required fields. Malformed files cause an explicit error and are never silently replaced; repair them before continuing.

Directory work runs in one batch subprocess after all eligibility decisions are complete. One Oracle query handles all requested names; multiple `IN` clauses within that query respect Oracle's 1,000-item list limit. Cache writes are serialized. The subprocess has a 45-second hard timeout. The batch worker uses the configured `organization_python` or auto-discovered Python environment (`.datasyncx-venv` / `.venv-build`). Valid exact-name cached mappings remain usable after a runtime/access failure, with their successful lookup time and refresh failure visible in Audit. Unresolved managers are shown as `Unresolved`, and otherwise-qualified rows remain in the report. Reports with lookup issues remain DRAFT and record an organization warning in Audit.

Organization is adjacent to Author Manager in the output report sheets and web app. The pipeline uses the per-user Python setting/cache without interactive identity-confirmation dialogs; ambiguous names remain unresolved.

The directory lookup searches eligible managers across all organizations, not an employee roster or an assumed KuAT subset. Organization descriptions come from each resolved identity; there are no AE/TE or whole-KuAT presets. Site KM and a KuAT substring are not membership rules; some KuAT employees are at PG. The app does not discover a full organization hierarchy, and current HR membership is not historical submission-time membership.

### DataSyncX Setup

DataSyncX declares Python `>=3.11,<3.14`; the report pipeline itself supports Python 3.10+ without live organization lookup. When running organization lookups, use a dedicated Python 3.11–3.13 environment with DataSyncX installed:

```powershell
python -m venv .datasyncx-venv
.\.datasyncx-venv\Scripts\python.exe -m pip install datasyncx==1.1.6
```

The pipeline automatically discovers `.datasyncx-venv` or `.venv-build` in the project root, or uses `organization_python` configured in `%LOCALAPPDATA%\xCCB_Report\settings.json`.

The adapter reads the installed `datasyncx.utils.get_user_email` helper's connection convention at runtime, then uses `datasyncx.utils.oracle_db.query_oracle` against `ALL.EMPLOYEE_HRDS / ATHRDS_WORKER`, excluding retired/terminated identities. No account values are copied into project code or user settings. Compatibility currently targets the inspected 1.1.6 helper; a changed helper convention needs revalidation.

The installed adapter calls `oracledb.init_oracle_client()` (thick mode). An approved, architecture-compatible native Oracle client, a working TNS resolution for `ALL.EMPLOYEE_HRDS`, corporate network/VPN and directory authorization are required separately. DataSyncX/pip installation alone does not supply these. Have IT provision them through approved procedures; this app does not install system clients or modify user-level Oracle/DataSyncX configuration. No Teams automation, Graph registration or another user's refresh is needed. If live access is unavailable, the user's own valid cache remains usable. A brand-new user without access/cache sees unresolved organizations and cannot reliably select them. Fresh-machine setup and complete KuAT hierarchy membership remain unverified.

Captures contain sanitized HTML and JSON manifests, without forms, hidden inputs, scripts, cookies, or authentication headers. Keep them inside approved storage. By default, four document workers overlap I/O; duplicate document references share one fetch per run. Each worker reuses its own authenticated HTTP session with the running Windows account and system certificate trust. Redirects are disabled. The session transport has 10-second connect and 25-second read timeouts; the optional PowerShell baseline retains its 25-second HTTP and 35-second process timeouts. Request starts share a one-second throttle by default, with at most two attempts for transient failures. 401/403 are not retried at application level. A 200 response without the expected iframe/panel is not a successful check. Capture failures and parser warnings appear in the report's Audit sheet. Completion order does not change the saved workbook's manager ordering.

### Performance controls

The settings in `config.example.json` configure pipeline execution. `http_transport` is `session` (default) or `powershell` (baseline); `document_workers` accepts 1-16; `request_interval_seconds` accepts 0.1-60. Keep the one-second default unless the site owner permits a higher request rate. Increasing worker count cannot bypass the shared throttle.

`reuse_evidence` is off by default; use `--reuse-evidence` on CLI or enable it in the web worker to reuse valid captured evidence. Only complete, validated whole-document evidence with a matching document identity and source hash is reused. Its age must be within both `live_cache_minutes` (15 by default) and `evidence_max_age_hours`. Invalid, incomplete, stale or future-dated evidence triggers a fresh capture. Reused evidence is identified in Audit; it is a snapshot and cannot reflect Actions changed after capture. A failed fresh capture never falls back to older evidence. Titles and Actions share one parse when evidence is loaded.

CLI overrides allow like-for-like comparisons using a new output filename each time:

```powershell
python -m xccb_report source.xlsx baseline.xlsx --live --transport powershell --force-refresh
python -m xccb_report source.xlsx session.xlsx --live --transport session --force-refresh
python -m xccb_report source.xlsx cached.xlsx --live --reuse-evidence
python -m xccb_report source.xlsx tuned.xlsx --live --workers 8 --interval 0.25 --force-refresh
```

The last command increases server load and requires permission to use that request rate. Summary records processing time before export, organization lookup time, unique documents, cache hits, HTTP attempts, transport and worker/spacing settings. HTTP and throttle times are sums across workers, not wall-clock durations; authentication handshakes are not counted as separate application request attempts. CLI logging also reports elapsed time including export.

Each output must have a new filename. Source and existing output workbooks are never overwritten. The report preserves source values, styles and hyperlinks, inserts `Organization` after `Author Manager`, puts the verified `Document` title after Phase, and appends `Flawless submission`. Column positions adapt to available optional source fields. Header row 3 becomes row 1. Summary and Audit record selection exceptions, evidence, matched identities and unresolved counts. Audit retains every input row outcome. The main sheet includes qualifying rows even when Actions classification is unresolved; missing settings or evidence produce a DRAFT without suppressing those rows.

Reports default to the current month in `Asia/Kuala_Lumpur`, using an inclusive first day and exclusive first day of the next month. Use `--all-dates` to process all available submission dates. Date selection does not change evidence freshness checks. Excel serials respect the source workbook's date epoch. Naive dates/times are local business values; aware timestamps use the business timezone.

## Completeness and classification

The current live reader records document scope and marks an Actions panel complete when capture finds the expected document iframe and parsing reports no errors. Before relying on live `Yes` results, compare this behavior against the xCCB portal and confirm that the panel contains the full active, closed and historical listings, including any pagination. Manually saved evidence needs an authorized verifier to record `scope: "document"`, `validated_by`, `validation_notes`, and whether that full listing was inspected in `complete`. The application reparses the captured HTML, verifies its document ID/hash/time, and rejects stale, future, malformed, or mismatched evidence. The default maximum evidence age is 24 hours.

- One matching `Assigned By` identity gives `No` once the evidence scope is confirmed, even if the remaining listing is incomplete.
- No match gives `Yes` only when the evidence records the listing as complete and parsing has no warnings.
- Otherwise the Yes/No cell stays blank and Audit explains why.
- An empty listing additionally requires an explicitly observed empty-state message: set `empty_state_verified: true` and `empty_state_text` to that exact visible message. An absent/blank table is not sufficient.

Each fresh live capture replaces the previous manifest. Attestations are trusted local inputs. Edit a saved manifest only to record verified observations.

After verifying the manifests in `outputs/evidence`, rerun without `--live` and choose a new output filename to generate the report from that validated evidence.

Evidence is grouped by Document ID only for explicitly whole-document scope. Duplicate references share one resolution within a run; optional fresh-cache reuse can avoid refetching across runs under the rules above. Failed live capture never falls back to an older successful result. Phase/version/source date remain visible in Audit. Do not reuse this cache for submission-specific results.

## Process flow

```mermaid
flowchart LR
    A[Workbook + configuration] --> B[Filter submission rows]
    B --> C[Qualified rows: resolve document IDs]
    C --> D[Read saved evidence or capture live Actions]
    D --> E[Verify evidence and classify Yes / No / unresolved]
    E --> F[Excel report + Summary + Audit]
    B -->|Excluded or unverified rows| F
```

`__main__.py` parses arguments and starts the report; `config.py` loads and validates `config.json`; `pipeline.py` coordinates eligibility, organization lookup and one capture per qualifying document; `workbook.py` reads the source and writes the formatted output workbook; `results.py` formats report rows and metadata; `filtering.py` owns all submission selection, deduplication, and classification; `organizations.py` owns the HR directory cache and DataSyncX worker; `site.py` fetches and sanitizes HTML; `actions.py` extracts action identities; `evidence.py` creates and verifies manifests. All source rows appear in Audit.

## Validation and findings

```powershell
.\.venv\Scripts\python -m pip install -r requirements-web.txt
.\.venv\Scripts\python -m pytest -q
```

See [INVESTIGATION.md](INVESTIGATION.md) for live observations, three-document proof of concept, publishing options and remaining business decisions. Synthetic tests cover rule boundaries, parser failures, verified empty states, evidence integrity, duplicate references, workbook preservation and failed live refresh. UI comparison and the complete production workflow remain unverified.
