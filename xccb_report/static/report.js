"use strict";

const element = (id) => document.getElementById(id);
const plural = (n, word) => n + " " + word + (n === 1 ? "" : "s");

function h(tag, className = "", text = "") {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== "") node.textContent = text;
  return node;
}

const statusPill = element("status-pill");
const availability = element("availability");
const themeToggle = element("theme-toggle");
const workspacePanel = element("workspace-panel");
const workspaceToggle = element("workspace-toggle");
const configSummary = element("config-summary");
const form = element("report-form");
const dropzone = element("dropzone");
const workbookInput = element("workbook");
const dropzoneLabel = element("dropzone-label");
const fileMeta = element("file-meta");
const fileActions = element("file-actions");
const clearFileBtn = element("clear-file");
const ssrsPanel = element("ssrs-panel");
const fetchLatestBtn = element("fetch-latest");
const ssrsLoading = element("ssrs-loading");
const ssrsStatus = element("ssrs-status");
const namesInput = element("names");
const namesCount = element("names-count");
const namesStatus = element("names-status");
const namesLoading = element("names-loading");
const applyNamesBtn = element("apply-names");
const resetNamesBtn = element("reset-names");
const clearNamesBtn = element("clear-names");
const processBtn = element("process");
const cancelBtn = element("cancel-job");
const progressPanel = element("progress-panel");
const jobStatus = element("job-status");
const jobElapsed = element("job-elapsed");
const jobProgress = element("job-progress");
const jobError = element("job-error");

const kpiSection = element("kpi-section");
const KPI_CARDS = [
  [element("kpi-qualified"), "Qualified"],
  [element("kpi-yes"), "Yes"],
  [element("kpi-no"), "No"],
  [element("kpi-unresolved"), "Unresolved Actions"],
  [element("kpi-excluded"), "Excluded"],
  [element("kpi-duplicates"), "Duplicate"],
];
const kpiRate = element("kpi-rate");
const kpiButtons = [...document.querySelectorAll("[data-kpi-filter]")];

const resultsSection = element("results");
const qualityBadge = element("quality-badge");
const qualityText = element("quality");
const reportMeta = element("report-meta");
const resultsLoading = element("results-loading");
const exportCsvBtn = element("export-csv");
const excelLink = element("excel");

const tabButtons = [...document.querySelectorAll("[role='tab']")];
const tabSubmissionsCount = element("tab-submissions-count");
const tabManagersCount = element("tab-managers-count");

const searchInput = element("search");
const resultFilter = element("result-filter");
const orgFilter = element("org-filter");
const phaseFilter = element("phase-filter");
const dateMode = element("date-mode");
const dateSelect = element("date");
const visibleCount = element("visible-count");
const managerChip = element("manager-chip");
const clearFiltersBtn = element("clear-filters");
const resetWidthsBtn = element("reset-widths");
const densityToggle = element("density-toggle");
const pageSizeSelect = element("page-size");
const paginationBox = element("pagination");
const prevPageBtn = element("prev-page");
const nextPageBtn = element("next-page");
const pageInfo = element("page-info");
const documentsTable = element("documents");
const emptyDocuments = element("empty-documents");
const emptyResetBtn = element("empty-reset");

const managerSearchInput = element("manager-search");
const managersTable = element("managers");
const summaryTable = element("summary-table");

function safeLocalGet(key) {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

function safeLocalSet(key, val) {
  try {
    localStorage.setItem(key, val);
  } catch {
    /* Storage unavailable */
  }
}

function safeLocalRemove(key) {
  try {
    localStorage.removeItem(key);
  } catch {
    /* Storage unavailable */
  }
}

function safeSessionGet(key) {
  try {
    return sessionStorage.getItem(key);
  } catch {
    return null;
  }
}

function safeSessionSet(key, val) {
  try {
    sessionStorage.setItem(key, val);
  } catch {
    /* Storage unavailable */
  }
}

function safeSessionRemove(key) {
  try {
    sessionStorage.removeItem(key);
  } catch {
    /* Storage unavailable */
  }
}

let uploadChunkSize = Number(document.body.dataset.chunkSize) || 512 * 1024;
let ssrsAvailable = document.body.dataset.ssrsEnabled === "1";
let currentJobId = safeSessionGet("job") || "";
let active = Boolean(currentJobId);
let available = false;
let fetchingLatest = false;
let reapplyingNames = false;
let canReapply = false;
let lastAppliedNamesKey = "";
let stagedUpload = null;
let processedSourceLabel = "";
let manualFile = null;
let fileValid = false;
let pollAbort = null;
let followTimer = null;
let elapsedTimer = null;
let jobStartedClient = 0;

let result = null;
let liveDocOffset = 0;
let liveDocuments = [];
let indexedDocs = [];
let indexedManagers = [];
let visibleDocCols = [];
let filteredDocs = [];
let filteredManagers = [];

let activeTab = "submissions";
let activeManager = "";
let docSort = { col: -1, desc: false };
let mgrSort = { col: -1, desc: false };
let currentPage = 1;
let density = safeSessionGet("density") || "comfortable";
let searchDebounce = null;

const ACTIVITY_BADGE = {
  approved: "badge-yes",
  acknowledged: "badge-info",
  acknowledge: "badge-info",
  "awaiting review": "badge-warn",
  awaiting: "badge-warn",
  cancelled: "badge-no",
  rejected: "badge-no",
};

const DOC_COL_CLASS = {
  0: "col-nowrap",
  1: "col-nowrap",
  2: "col-manager",
  3: "col-org",
  4: "col-phase",
  5: "col-title",
  6: "col-nowrap",
  7: "col-nowrap",
  8: "col-reviewers",
  9: "col-nowrap",
  10: "col-notes",
};

const DOC_WIDTHS_KEY = "xccb-doc-col-widths";
const MGR_WIDTHS_KEY = "xccb-mgr-col-widths";
const MIN_COL_WIDTH = 64;
const MAX_COL_WIDTH = 900;
const DOC_DEFAULT_WIDTHS = {
  0: 98,
  1: 118,
  2: 140,
  3: 128,
  4: 92,
  5: 170,
  6: 102,
  7: 112,
  8: 126,
  9: 114,
  10: 104,
};
const MGR_DEFAULT_WIDTHS = {
  0: 210,
  1: 230,
  2: 110,
  3: 90,
  4: 90,
  5: 115,
  6: 160,
};
const DOC_TOOLTIP_COLS = new Set([2, 3, 4, 5, 8, 10]);

function loadSavedWidths(key) {
  try {
    const raw = JSON.parse(localStorage.getItem(key) || "{}");
    if (!raw || typeof raw !== "object") return {};
    const clean = {};
    for (const [k, v] of Object.entries(raw)) {
      const num = Number(v);
      if (Number.isFinite(num) && num >= MIN_COL_WIDTH && num <= MAX_COL_WIDTH) {
        clean[Number(k)] = Math.round(num);
      }
    }
    return clean;
  } catch {
    return {};
  }
}

function saveWidths(key, map) {
  try {
    if (Object.keys(map).length === 0) localStorage.removeItem(key);
    else localStorage.setItem(key, JSON.stringify(map));
  } catch {
    /* Storage unavailable */
  }
}

let docColWidths = loadSavedWidths(DOC_WIDTHS_KEY);
let mgrColWidths = loadSavedWidths(MGR_WIDTHS_KEY);
let colWidthGroup = null;

function ensureWidthRuleGroup() {
  if (colWidthGroup) return colWidthGroup;
  const sheet =
    [...document.styleSheets].find((s) => (s.href || "").includes("report.css")) ||
    document.styleSheets[0];
  if (!sheet) return null;
  const idx = sheet.insertRule("@media all {}", sheet.cssRules.length);
  colWidthGroup = sheet.cssRules[idx];
  return colWidthGroup;
}

function getDocColWidth(idx) {
  return docColWidths[idx] ?? DOC_DEFAULT_WIDTHS[idx] ?? 130;
}

function getMgrColWidth(idx) {
  return mgrColWidths[idx] ?? MGR_DEFAULT_WIDTHS[idx] ?? 130;
}

function syncColumnWidthRules() {
  resetWidthsBtn.hidden = Object.keys(docColWidths).length === 0;
  const group = ensureWidthRuleGroup();
  if (!group) return;
  while (group.cssRules.length > 0) {
    group.deleteRule(0);
  }
  const docCols = visibleDocCols.length
    ? visibleDocCols.map(({ idx }) => idx)
    : Object.keys(DOC_DEFAULT_WIDTHS).map(Number);
  const totalDoc = docCols.reduce((sum, idx) => sum + getDocColWidth(idx), 0);
  group.insertRule(
    `#documents { width: ${totalDoc}px; min-width: ${totalDoc}px; max-width: ${totalDoc}px; }`,
    group.cssRules.length
  );
  for (const idx of docCols) {
    const w = getDocColWidth(idx);
    group.insertRule(
      `#documents col[data-col="${idx}"], #documents th[data-col="${idx}"], #documents td[data-col="${idx}"] { width: ${w}px; min-width: ${w}px; max-width: ${w}px; }`,
      group.cssRules.length
    );
  }
  if (Object.keys(mgrColWidths).length > 0) {
    const mgrCols = [0, 1, 2, 3, 4, 5, 6];
    const totalMgr = mgrCols.reduce((sum, idx) => sum + getMgrColWidth(idx), 0);
    group.insertRule(
      `#managers { width: ${totalMgr}px; min-width: ${totalMgr}px; max-width: ${totalMgr}px; }`,
      group.cssRules.length
    );
    for (const idx of mgrCols) {
      const w = getMgrColWidth(idx);
      group.insertRule(
        `#managers col[data-col="${idx}"], #managers th[data-col="${idx}"], #managers td[data-col="${idx}"] { width: ${w}px; min-width: ${w}px; max-width: ${w}px; }`,
        group.cssRules.length
      );
    }
  }
}

documentsTable.classList.add("resizable-table");
managersTable.classList.add("resizable-table");
resetWidthsBtn.addEventListener("click", () => {
  docColWidths = {};
  saveWidths(DOC_WIDTHS_KEY, docColWidths);
  syncColumnWidthRules();
});

function normalize(value) {
  return String(value ?? "").trim().replace(/\s+/g, " ").toLowerCase();
}

function parseUniqueNames(text) {
  const seen = new Set();
  const out = [];
  for (const line of String(text || "").split(/\r?\n/)) {
    const clean = line.trim().replace(/\s+/g, " ");
    const key = clean.toLowerCase();
    if (key && !seen.has(key)) {
      seen.add(key);
      out.push(clean);
    }
  }
  return out;
}

function formatBytes(bytes) {
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / (1024 * 1024)).toFixed(2) + " MB";
}

function formatDuration(seconds) {
  const total = Math.max(0, Math.floor(seconds));
  return Math.floor(total / 60) + ":" + String(total % 60).padStart(2, "0");
}

/* Theme & Density */
function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
}

const savedTheme = safeLocalGet("xccb-theme");
applyTheme(
  savedTheme === "dark" || savedTheme === "light"
    ? savedTheme
    : window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches
      ? "dark"
      : "light"
);

themeToggle.addEventListener("click", () => {
  const next = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
  applyTheme(next);
  safeLocalSet("xccb-theme", next);
});

function applyDensity() {
  documentsTable.dataset.density = density;
  managersTable.dataset.density = density;
  densityToggle.textContent = density === "compact" ? "Comfortable view" : "Compact view";
}
applyDensity();

densityToggle.addEventListener("click", () => {
  density = density === "compact" ? "comfortable" : "compact";
  safeSessionSet("density", density);
  applyDensity();
});

/* Session Persistence */
if (safeSessionGet("names-edited") === "1") {
  const savedNames = safeSessionGet("names");
  if (savedNames !== null) namesInput.value = savedNames;
}
for (const field of [searchInput, dateMode, resultFilter, pageSizeSelect]) {
  const saved = safeSessionGet(field.id);
  if (saved !== null) field.value = saved;
  field.addEventListener(field.tagName === "SELECT" ? "change" : "input", () => {
    safeSessionSet(field.id, field.value);
  });
}

function setWorkspaceCollapsed(collapsed) {
  workspacePanel.dataset.collapsed = collapsed ? "true" : "false";
  workspaceToggle.setAttribute("aria-expanded", String(!collapsed));
}

workspaceToggle.addEventListener("click", () => {
  setWorkspaceCollapsed(workspacePanel.dataset.collapsed !== "true");
});

function currentNamesKey() {
  return parseUniqueNames(namesInput.value)
    .map((n) => n.toLowerCase())
    .join("\n");
}

function namesKeyFromList(list) {
  return parseUniqueNames((list || []).join("\n"))
    .map((n) => n.toLowerCase())
    .join("\n");
}

function updateConfigSummary() {
  const count = parseUniqueNames(namesInput.value).length;
  const namesLabel = plural(count, "name");
  namesCount.textContent = count === 0 ? "0 names (blank reviewers only)" : namesLabel;
  let sourceLabel = "No workbook";
  if (manualFile) {
    sourceLabel = manualFile.name;
  } else if (stagedUpload) {
    sourceLabel = "Fetched: " + stagedUpload.filename;
  } else if (processedSourceLabel && canReapply) {
    sourceLabel = processedSourceLabel;
  }
  configSummary.textContent = sourceLabel + " · " + namesLabel;
  updateApplyNamesButton();
}

function updateApplyNamesButton() {
  const show = Boolean(canReapply && currentJobId && result && !result._live && !active);
  applyNamesBtn.hidden = !show;
  if (!show) return;
  const dirty = currentNamesKey() !== lastAppliedNamesKey;
  applyNamesBtn.disabled = reapplyingNames || !dirty;
  applyNamesBtn.textContent = reapplyingNames ? "Updating…" : "Apply names";
}

function setNamesStatus(message, isError = false) {
  namesStatus.textContent = message || "";
  namesStatus.classList.toggle("field-error", Boolean(isError));
  namesStatus.hidden = !message;
}

function abortStagedUpload() {
  if (!stagedUpload) return;
  const id = stagedUpload.upload_id;
  stagedUpload = null;
  fetch("api/uploads/" + id + "/abort", {
    method: "POST",
    headers: { "X-Report-Request": "1" },
  }).catch(() => {});
}

function validateSelectedFile() {
  const file = manualFile;
  delete dropzone.dataset.hasFile;
  delete dropzone.dataset.invalid;

  const setInvalid = (label, reason) => {
    fileValid = false;
    dropzone.dataset.invalid = "true";
    dropzoneLabel.textContent = label;
    fileMeta.textContent = reason;
    fileMeta.hidden = false;
  };

  if (!file && !stagedUpload) {
    fileValid = false;
    dropzoneLabel.replaceChildren("Drop .xlsx workbook here or ", h("span", "dropzone-browse", "browse"));
    fileMeta.textContent = "";
    fileMeta.hidden = true;
    fileActions.hidden = true;
  } else if (!file && stagedUpload) {
    fileValid = true;
    dropzone.dataset.hasFile = "true";
    dropzoneLabel.textContent = stagedUpload.filename;
    fileMeta.textContent = formatBytes(stagedUpload.size) + " · Fetched from xCCB Report Server · Ready to process";
    fileMeta.hidden = false;
    fileActions.hidden = false;
  } else {
    fileActions.hidden = false;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      setInvalid(file.name, "Invalid format — choose an unencrypted .xlsx workbook.");
    } else if (file.size === 0) {
      setInvalid(file.name, "Selected file is empty.");
    } else {
      fileValid = true;
      dropzone.dataset.hasFile = "true";
      dropzoneLabel.textContent = file.name;
      fileMeta.textContent = formatBytes(file.size) + " · Ready to process";
      fileMeta.hidden = false;
    }
  }
  updateConfigSummary();
  updateButtons();
}

workbookInput.addEventListener("change", () => {
  abortStagedUpload();
  manualFile = workbookInput.files[0] || null;
  validateSelectedFile();
});

for (const evt of ["dragenter", "dragover"]) {
  dropzone.addEventListener(evt, (event) => {
    event.preventDefault();
    if (!active && !fetchingLatest) dropzone.dataset.drag = "true";
  });
}
for (const evt of ["dragleave", "drop"]) {
  dropzone.addEventListener(evt, () => {
    delete dropzone.dataset.drag;
  });
}
dropzone.addEventListener("drop", (event) => {
  if (active || fetchingLatest) {
    event.preventDefault();
    return;
  }
  const files = event.dataTransfer && event.dataTransfer.files;
  if (files && files.length) {
    event.preventDefault();
    abortStagedUpload();
    manualFile = files[0];
    try {
      workbookInput.files = files;
    } catch {
      /* Fallback to manualFile */
    }
    validateSelectedFile();
  }
});

clearFileBtn.addEventListener("click", () => {
  abortStagedUpload();
  workbookInput.value = "";
  manualFile = null;
  validateSelectedFile();
});

fetchLatestBtn.addEventListener("click", async () => {
  if (active || fetchingLatest || !available || !ssrsAvailable) return;
  fetchingLatest = true;
  ssrsLoading.hidden = false;
  ssrsStatus.classList.remove("field-error");
  ssrsStatus.textContent = "Fetching latest report from xCCB Report Server…";
  ssrsStatus.hidden = false;
  showError("");
  updateButtons();
  const labelSpan = fetchLatestBtn.querySelector("span");
  if (labelSpan) labelSpan.textContent = "Fetching…";
  try {
    abortStagedUpload();
    workbookInput.value = "";
    manualFile = null;
    const fetched = await api("api/uploads/ssrs", {
      method: "POST",
      headers: { "X-Report-Request": "1" },
    });
    stagedUpload = fetched;
    ssrsStatus.textContent = "";
    ssrsStatus.hidden = true;
    validateSelectedFile();
  } catch (error) {
    ssrsStatus.classList.add("field-error");
    ssrsStatus.textContent = error.message || "Could not fetch workbook from xCCB Report Server.";
    ssrsStatus.hidden = false;
  } finally {
    fetchingLatest = false;
    ssrsLoading.hidden = true;
    if (labelSpan) labelSpan.textContent = "Fetch latest report";
    updateButtons();
  }
});

function setNames(value, edited = true) {
  namesInput.value = value;
  if (edited) {
    safeSessionSet("names-edited", "1");
    safeSessionSet("names", value);
  } else {
    safeSessionRemove("names-edited");
    safeSessionRemove("names");
  }
  setNamesStatus("");
  updateConfigSummary();
}

for (const evt of ["focus", "click"]) {
  namesInput.addEventListener(evt, () => {
    if (workspacePanel.dataset.collapsed === "true") {
      setWorkspaceCollapsed(false);
    }
  });
}

namesInput.addEventListener("input", () => {
  safeSessionSet("names-edited", "1");
  safeSessionSet("names", namesInput.value);
  setNamesStatus("");
  updateConfigSummary();
});
namesInput.addEventListener("keydown", (evt) => {
  if ((evt.ctrlKey || evt.metaKey) && evt.key === "Enter" && !applyNamesBtn.hidden && !applyNamesBtn.disabled) {
    evt.preventDefault();
    applyNamesBtn.click();
  }
});
resetNamesBtn.addEventListener("click", () => setNames(namesInput.defaultValue, false));
clearNamesBtn.addEventListener("click", () => setNames("", true));

function updateButtons() {
  const busy = active || fetchingLatest || reapplyingNames;
  processBtn.disabled = busy || !available || !(fileValid || (canReapply && Boolean(currentJobId)));
  workbookInput.disabled = busy;
  cancelBtn.hidden = !active;
  fetchLatestBtn.disabled = busy || !available || !ssrsAvailable;
  resetNamesBtn.disabled = reapplyingNames;
  clearNamesBtn.disabled = reapplyingNames;
  updateApplyNamesButton();
}

/* API & Upload */
async function api(url, options) {
  const response = await fetch(url, options);
  if (response.ok) return response.json();
  const payload = await response.json().catch(() => ({}));
  const error = new Error(payload.error || "The report service is unavailable.");
  error.status = response.status;
  throw error;
}

function uploadJob(formData, onProgress) {
  return new Promise((resolve, reject) => {
    const xhr = new XMLHttpRequest();
    xhr.open("POST", "api/jobs");
    xhr.setRequestHeader("X-Report-Request", "1");
    xhr.responseType = "json";
    if (xhr.upload && onProgress) {
      xhr.upload.addEventListener("progress", (evt) => {
        if (evt.lengthComputable && evt.total > 0) onProgress(evt.loaded, evt.total);
      });
    }
    xhr.addEventListener("load", () => {
      const payload = xhr.response || {};
      if (xhr.status >= 200 && xhr.status < 300) {
        resolve(payload);
      } else {
        const error = new Error(payload.error || "Upload failed.");
        error.status = xhr.status;
        reject(error);
      }
    });
    xhr.addEventListener("error", () => {
      reject(new Error("Network error while uploading workbook."));
    });
    xhr.send(formData);
  });
}

async function uploadJobChunked(file, names, onProgress) {
  const init = await api("api/uploads", {
    method: "POST",
    headers: {
      "X-Report-Request": "1",
      "Content-Type": "application/json",
    },
    body: JSON.stringify({ filename: file.name }),
  });
  const uploadId = init.upload_id;
  const chunkSize = Math.max(64 * 1024, Number(init.chunk_size) || uploadChunkSize);
  try {
    let offset = 0;
    let index = 0;
    while (offset < file.size) {
      const slice = file.slice(offset, offset + chunkSize);
      const response = await fetch("api/uploads/" + uploadId + "/chunk?index=" + index, {
        method: "POST",
        headers: {
          "X-Report-Request": "1",
          "Content-Type": "application/octet-stream",
        },
        body: slice,
      });
      if (!response.ok) {
        const payload = await response.json().catch(() => ({}));
        const error = new Error(payload.error || "Upload failed (HTTP " + response.status + ").");
        error.status = response.status;
        throw error;
      }
      offset += slice.size;
      index += 1;
      if (onProgress) onProgress(offset, file.size);
    }
    return await api("api/uploads/" + uploadId + "/complete", {
      method: "POST",
      headers: {
        "X-Report-Request": "1",
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ names }),
    });
  } catch (error) {
    fetch("api/uploads/" + uploadId + "/abort", {
      method: "POST",
      headers: { "X-Report-Request": "1" },
    }).catch(() => {});
    throw error;
  }
}

async function refreshAvailability() {
  try {
    const status = await api("api/status");
    if (status.chunk_size > 0) uploadChunkSize = status.chunk_size;
    if (typeof status.ssrs_enabled === "boolean") {
      ssrsAvailable = status.ssrs_enabled;
      if (ssrsPanel) ssrsPanel.hidden = !ssrsAvailable;
      validateSelectedFile();
    }
    if (Array.isArray(status.default_names) && status.default_names.length > 0) {
      const syncedDefaults = status.default_names.join("\n");
      if (namesInput.defaultValue !== syncedDefaults) {
        namesInput.defaultValue = syncedDefaults;
      }
      if (safeSessionGet("names-edited") !== "1" && !namesInput.value.trim()) {
        namesInput.value = syncedDefaults;
        updateConfigSummary();
      }
    }
    available = Boolean(status.enabled && status.worker_online);
    if (!status.enabled) {
      statusPill.dataset.state = "disabled";
      availability.textContent = "Live reporting is disabled";
    } else if (status.self_contained && status.missing_credentials) {
      statusPill.dataset.state = "offline";
      availability.textContent = "Set XCCB_USER & XCCB_PASSWORD in StudioAI Secrets";
    } else if (!status.worker_online) {
      statusPill.dataset.state = "offline";
      availability.textContent = "Windows worker offline";
    } else if (status.active_jobs > 0) {
      statusPill.dataset.state = "busy";
      availability.textContent =
        (status.self_contained ? "StudioAI online · " : "Windows worker online · ") +
        plural(status.active_jobs, "active job");
    } else {
      statusPill.dataset.state = "online";
      availability.textContent = status.self_contained
        ? "StudioAI online · Self-contained"
        : "Windows worker online";
    }
  } catch {
    available = false;
    statusPill.dataset.state = "offline";
    availability.textContent = "Report service unavailable";
  }
  updateButtons();
}

/* Elapsed Timer & Progress Helpers */
function startElapsedClock(initialElapsed = 0) {
  stopElapsedClock();
  jobStartedClient = performance.now() - initialElapsed * 1000;
  const tick = () => {
    jobElapsed.textContent = formatDuration((performance.now() - jobStartedClient) / 1000);
  };
  tick();
  elapsedTimer = setInterval(tick, 1000);
}

function stopElapsedClock() {
  if (elapsedTimer) {
    clearInterval(elapsedTimer);
    elapsedTimer = null;
  }
}

function stopJobUi(clearStored = false) {
  stopElapsedClock();
  progressPanel.hidden = true;
  if (clearStored) {
    safeSessionRemove("job");
    currentJobId = "";
  }
}

function setProgressDeterminate(value, max) {
  const safeMax = Math.max(1, max);
  jobProgress.max = safeMax;
  jobProgress.value = Math.min(Math.max(0, value), safeMax);
}

function setProgressIndeterminate() {
  jobProgress.removeAttribute("value");
}

function showError(message) {
  jobError.textContent = message || "";
  jobError.hidden = !message;
}

/* KPI Cards */
function updateKpis(counts) {
  if (!counts || !Object.keys(counts).length) return;
  for (const [node, key] of KPI_CARDS) {
    node.textContent = Number(counts[key] || 0).toLocaleString();
  }
  const qualified = Number(counts.Qualified || 0);
  const yes = Number(counts.Yes || 0);
  kpiRate.textContent =
    qualified > 0 ? ((yes / qualified) * 100).toFixed(1) + "% pass rate" : "— pass rate";
  kpiSection.hidden = false;
}

function syncKpiSelection() {
  const val = resultFilter.value;
  for (const btn of kpiButtons) {
    btn.setAttribute("aria-pressed", String(btn.dataset.kpiFilter === val));
  }
}

for (const btn of kpiButtons) {
  btn.addEventListener("click", () => {
    if (!result) return;
    resultFilter.value = btn.dataset.kpiFilter;
    safeSessionSet("result-filter", resultFilter.value);
    switchTab("submissions");
    currentPage = 1;
    filterDocuments();
  });
}

/* Tabs */
function switchTab(tabName) {
  activeTab = tabName;
  for (const btn of tabButtons) {
    const selected = btn.dataset.tab === tabName;
    btn.setAttribute("aria-selected", String(selected));
    btn.tabIndex = selected ? 0 : -1;
    const panel = element(btn.getAttribute("aria-controls"));
    if (panel) panel.hidden = !selected;
  }
}

for (const btn of tabButtons) {
  btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  btn.addEventListener("keydown", (evt) => {
    const idx = tabButtons.indexOf(btn);
    const moves = {
      ArrowRight: (idx + 1) % tabButtons.length,
      ArrowLeft: (idx - 1 + tabButtons.length) % tabButtons.length,
      Home: 0,
      End: tabButtons.length - 1,
    };
    if (evt.key in moves) {
      evt.preventDefault();
      const target = tabButtons[moves[evt.key]];
      target.focus();
      switchTab(target.dataset.tab);
    }
  });
}

/* Pre-index Report Data Once */
function indexReport(data, options = {}) {
  const docs = data.documents || [];
  const isLive = Boolean(options.live);
  const hasActivity =
    (isLive && docs.length === 0) ||
    docs.some((row) => String(row[7] || "").trim() !== "");
  visibleDocCols = data.document_headers
    .map((label, idx) => ({ idx, label }))
    .filter(({ idx }) => idx !== 7 || hasActivity);

  indexedDocs = docs.map((row, order) => {
    const dateMatch = /^\d{4}-\d{2}-\d{2}/.exec(row[6] || "");
    const day = dateMatch ? dateMatch[0] : "";
    const docIdStr = String(row[1] || "");
    const manager = row[2] || "(Not specified)";
    return {
      order,
      raw: row,
      result: row[0] || "",
      docNum: /^\d+$/.test(docIdStr) ? Number(docIdStr) : null,
      manager,
      managerNorm: normalize(manager),
      org: row[3] || "Unresolved",
      phase: String(row[4] || "").trim() || "(Blank)",
      day,
      month: day ? day.slice(0, 7) : "",
      searchBlob: row.map((v) => String(v ?? "").toLowerCase()).join("\n"),
    };
  });

  indexedManagers = (data.managers || []).map((row, order) => {
    const qualified = Number(row[2] || 0);
    const yes = Number(row[3] || 0);
    const manager = row[0] || "(Not specified)";
    return {
      order,
      raw: row,
      manager,
      org: row[1] || "Unresolved",
      qualified,
      rate: qualified > 0 ? (yes / qualified) * 100 : 0,
      searchBlob: (String(row[0] || "") + "\n" + String(row[1] || "")).toLowerCase(),
    };
  });

  tabSubmissionsCount.textContent = indexedDocs.length.toLocaleString();
  tabManagersCount.textContent = indexedManagers.length.toLocaleString();

  populateSelect(
    orgFilter,
    "All organizations",
    [...new Set(indexedDocs.map((d) => d.org))].sort((a, b) => a.localeCompare(b)),
    (isLive ? orgFilter.value : "") || safeSessionGet("org-filter") || ""
  );
  populateSelect(
    phaseFilter,
    "All phases",
    [...new Set(indexedDocs.map((d) => d.phase))].sort((a, b) => a.localeCompare(b)),
    (isLive ? phaseFilter.value : "") || safeSessionGet("phase-filter") || ""
  );
  populateDates((isLive ? dateSelect.value : "") || safeSessionGet("submitted-date") || "");
}

function populateSelect(selectEl, defaultLabel, values, selected) {
  selectEl.replaceChildren(new Option(defaultLabel, ""));
  for (const val of values) selectEl.add(new Option(val, val));
  selectEl.value = values.includes(selected) ? selected : "";
}

function populateDates(selected) {
  const isMonth = dateMode.value === "month";
  const values = [
    ...new Set(indexedDocs.map((d) => (isMonth ? d.month : d.day)).filter(Boolean)),
  ]
    .sort()
    .reverse();
  populateSelect(dateSelect, "All dates", values, selected);
}

/* Generic Sorting */
function compareValues(a, b, desc) {
  const dir = desc ? -1 : 1;
  if (a === b) return 0;
  if (a === "" || a === null || a === undefined) return 1;
  if (b === "" || b === null || b === undefined) return -1;
  if (typeof a === "number" && typeof b === "number") return (a - b) * dir;
  return (
    String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: "base" }) * dir
  );
}

function sortItems(list, sortState, valueOf) {
  if (sortState.col < 0) return list;
  return [...list].sort(
    (a, b) =>
      compareValues(valueOf(a, sortState.col), valueOf(b, sortState.col), sortState.desc) ||
      a.order - b.order
  );
}

function docSortValue(item, col) {
  if (col === 0) return item.raw[0] || "Unresolved";
  if (col === 1 && item.docNum !== null) return item.docNum;
  return item.raw[col];
}

function mgrSortValue(item, col) {
  return col === 6 ? item.rate : col >= 2 ? Number(item.raw[col] || 0) : item.raw[col];
}

/* Cell & Header Builders */
function createResultBadge(val) {
  if (val === "Yes") return h("span", "badge badge-yes", "Yes");
  if (val === "No") return h("span", "badge badge-no", "No");
  return h("span", "badge badge-warn", "Unresolved");
}

function createActivityCell(val) {
  const text = String(val ?? "");
  const cls = ACTIVITY_BADGE[normalize(text)];
  return cls && text ? h("span", "badge " + cls, text) : document.createTextNode(text);
}

function createWorkspaceCell(url) {
  if (!url) return document.createTextNode("—");
  const wrap = h("div", "ws-actions");
  const link = h("a", "ws-link", "Open ↗");
  link.href = url;
  link.target = "_blank";
  link.rel = "noopener noreferrer";
  link.title = "Open xCCB document workspace";
  wrap.append(link);

  if (navigator.clipboard && navigator.clipboard.writeText) {
    const copyBtn = h("button", "copy-btn", "Copy");
    copyBtn.type = "button";
    copyBtn.title = "Copy workspace URL";
    copyBtn.addEventListener("click", async (evt) => {
      evt.stopPropagation();
      try {
        await navigator.clipboard.writeText(url);
        copyBtn.dataset.copied = "true";
        copyBtn.textContent = "Copied";
        setTimeout(() => {
          delete copyBtn.dataset.copied;
          copyBtn.textContent = "Copy";
        }, 1400);
      } catch {
        /* Clipboard unavailable */
      }
    });
    wrap.append(copyBtn);
  }
  return wrap;
}

function buildColGroup(headers) {
  const colgroup = h("colgroup");
  for (const { idx } of headers) {
    const col = h("col");
    col.dataset.col = String(idx);
    colgroup.append(col);
  }
  return colgroup;
}

function buildSortableHeader(headers, sortState, onSort, numCols = new Set(), resizeConfig = null) {
  const thead = h("thead");
  const tr = h("tr");
  for (const { idx, label } of headers) {
    const th = h("th", numCols.has(idx) ? "col-num" : "");
    th.scope = "col";
    th.dataset.col = String(idx);
    const isSorted = sortState.col === idx;
    th.setAttribute(
      "aria-sort",
      isSorted ? (sortState.desc ? "descending" : "ascending") : "none"
    );
    const btn = h("button", "sort-btn");
    btn.type = "button";
    btn.title = "Sort by " + label;
    const icon = h("span", "sort-icon", isSorted ? (sortState.desc ? "↓" : "↑") : "↕");
    icon.setAttribute("aria-hidden", "true");
    btn.append(h("span", "", label), icon);
    btn.addEventListener("click", () => onSort(idx));
    th.append(btn);

    if (resizeConfig) {
      const resizer = h("span", "col-resizer");
      resizer.setAttribute("role", "separator");
      resizer.setAttribute("aria-orientation", "vertical");
      resizer.title = "Drag to resize · Double-click to reset";
      resizer.addEventListener("click", (evt) => evt.stopPropagation());
      resizer.addEventListener("dblclick", (evt) => {
        evt.preventDefault();
        evt.stopPropagation();
        resizeConfig.onReset(idx);
      });
      resizer.addEventListener("mousedown", (evt) => {
        if (evt.button !== 0) return;
        evt.preventDefault();
        evt.stopPropagation();
        const startX = evt.clientX;
        const startWidth =
          Math.round(th.getBoundingClientRect().width) || resizeConfig.getWidth(idx);
        th.dataset.resizing = "true";
        document.body.dataset.colResizing = "true";

        const onMove = (moveEvt) => {
          const nextWidth = Math.min(
            MAX_COL_WIDTH,
            Math.max(MIN_COL_WIDTH, Math.round(startWidth + (moveEvt.clientX - startX)))
          );
          resizeConfig.onResize(idx, nextWidth, false);
        };

        const onUp = (upEvt) => {
          window.removeEventListener("mousemove", onMove);
          window.removeEventListener("mouseup", onUp);
          delete th.dataset.resizing;
          delete document.body.dataset.colResizing;
          const finalWidth = Math.min(
            MAX_COL_WIDTH,
            Math.max(MIN_COL_WIDTH, Math.round(startWidth + (upEvt.clientX - startX)))
          );
          resizeConfig.onResize(idx, finalWidth, true);
        };

        window.addEventListener("mousemove", onMove);
        window.addEventListener("mouseup", onUp);
      });
      th.append(resizer);
    }

    tr.append(th);
  }
  thead.append(tr);
  return thead;
}

const docResizeConfig = {
  getWidth: getDocColWidth,
  onResize(idx, width, commit) {
    docColWidths[idx] = width;
    if (commit) saveWidths(DOC_WIDTHS_KEY, docColWidths);
    syncColumnWidthRules();
  },
  onReset(idx) {
    delete docColWidths[idx];
    saveWidths(DOC_WIDTHS_KEY, docColWidths);
    syncColumnWidthRules();
  },
};

const mgrResizeConfig = {
  getWidth: getMgrColWidth,
  onResize(idx, width, commit) {
    if (Object.keys(mgrColWidths).length === 0) {
      for (const thEl of managersTable.querySelectorAll("thead th[data-col]")) {
        const colId = Number(thEl.dataset.col);
        mgrColWidths[colId] = Math.round(thEl.getBoundingClientRect().width) || getMgrColWidth(colId);
      }
    }
    mgrColWidths[idx] = width;
    if (commit) saveWidths(MGR_WIDTHS_KEY, mgrColWidths);
    syncColumnWidthRules();
  },
  onReset(idx) {
    delete mgrColWidths[idx];
    saveWidths(MGR_WIDTHS_KEY, mgrColWidths);
    syncColumnWidthRules();
  },
};

/* Render Tables */
function renderDocumentsTable() {
  const totalFiltered = filteredDocs.length;
  const pageSize = Number(pageSizeSelect.value) || 0;
  const totalPages = pageSize > 0 ? Math.max(1, Math.ceil(totalFiltered / pageSize)) : 1;
  currentPage = Math.min(Math.max(1, currentPage), totalPages);

  const start = pageSize > 0 ? (currentPage - 1) * pageSize : 0;
  const end = pageSize > 0 ? Math.min(start + pageSize, totalFiltered) : totalFiltered;
  const slice = filteredDocs.slice(start, end);

  paginationBox.hidden = totalPages <= 1;
  if (totalPages > 1) {
    pageInfo.textContent = currentPage + " / " + totalPages;
    prevPageBtn.disabled = currentPage <= 1;
    nextPageBtn.disabled = currentPage >= totalPages;
  }

  emptyDocuments.hidden = totalFiltered > 0 || indexedDocs.length === 0;

  const colgroup = buildColGroup(visibleDocCols);
  const thead = buildSortableHeader(
    visibleDocCols,
    docSort,
    (colIdx) => {
      docSort = { col: colIdx, desc: docSort.col === colIdx ? !docSort.desc : false };
      filteredDocs = sortItems(filteredDocs, docSort, docSortValue);
      renderDocumentsTable();
    },
    new Set(),
    docResizeConfig
  );

  const tbody = h("tbody");
  const frag = document.createDocumentFragment();
  for (const item of slice) {
    const tr = h("tr");
    if (item.result) tr.dataset.result = item.result;
    for (const { idx } of visibleDocCols) {
      const td = h("td", DOC_COL_CLASS[idx] || "");
      td.dataset.col = String(idx);
      const val = item.raw[idx];
      if (idx === 0) td.append(createResultBadge(val));
      else if (idx === 7) td.append(createActivityCell(val));
      else if (idx === 9) td.append(createWorkspaceCell(val));
      else {
        const text = String(val ?? "");
        td.textContent = text;
        if (text && DOC_TOOLTIP_COLS.has(idx)) td.title = text;
      }
      tr.append(td);
    }
    frag.append(tr);
  }
  tbody.append(frag);
  syncColumnWidthRules();
  documentsTable.replaceChildren(colgroup, thead, tbody);

  visibleCount.textContent =
    pageSize > 0 && totalFiltered > pageSize
      ? `Showing ${(start + 1).toLocaleString()}–${end.toLocaleString()} of ${totalFiltered.toLocaleString()} matching (${indexedDocs.length.toLocaleString()} total)`
      : `${totalFiltered.toLocaleString()} of ${indexedDocs.length.toLocaleString()} submissions`;
}

function hasActiveFilters() {
  return Boolean(
    searchInput.value.trim() ||
      resultFilter.value !== "all" ||
      orgFilter.value ||
      phaseFilter.value ||
      dateSelect.value ||
      activeManager
  );
}

function filterDocuments() {
  if (!result) return;
  const query = searchInput.value.trim().toLowerCase();
  const resVal = resultFilter.value;
  const orgVal = orgFilter.value;
  const phaseVal = phaseFilter.value;
  const dateVal = dateSelect.value;
  const isMonth = dateMode.value === "month";
  const mgrNorm = activeManager ? normalize(activeManager) : "";

  const matched = indexedDocs.filter((doc) => {
    if (resVal !== "all" && doc.result !== resVal) return false;
    if (orgVal && doc.org !== orgVal) return false;
    if (phaseVal && doc.phase !== phaseVal) return false;
    if (dateVal && (isMonth ? doc.month : doc.day) !== dateVal) return false;
    if (mgrNorm && doc.managerNorm !== mgrNorm) return false;
    if (query && !doc.searchBlob.includes(query)) return false;
    return true;
  });

  filteredDocs = sortItems(matched, docSort, docSortValue);
  clearFiltersBtn.hidden = !hasActiveFilters();
  managerChip.hidden = !activeManager;
  if (activeManager) managerChip.textContent = "Manager: " + activeManager + " ×";
  syncKpiSelection();
  renderDocumentsTable();
}

function renderManagersTable() {
  if (!result) return;
  const query = managerSearchInput.value.trim().toLowerCase();
  const matched = query
    ? indexedManagers.filter((m) => m.searchBlob.includes(query))
    : indexedManagers;
  filteredManagers = sortItems(matched, mgrSort, mgrSortValue);

  const headers = [
    ...result.manager_headers.map((label, idx) => ({ idx, label })),
    { idx: 6, label: "Flawless rate" },
  ];
  const colgroup = buildColGroup(headers);
  const thead = buildSortableHeader(
    headers,
    mgrSort,
    (colIdx) => {
      mgrSort = {
        col: colIdx,
        desc: mgrSort.col === colIdx ? !mgrSort.desc : colIdx >= 2,
      };
      renderManagersTable();
    },
    new Set([2, 3, 4, 5, 6]),
    mgrResizeConfig
  );

  const tbody = h("tbody");
  const frag = document.createDocumentFragment();
  for (const item of filteredManagers) {
    const tr = h("tr", "manager-row");
    tr.title = "Click to filter Submissions by " + item.manager;
    tr.addEventListener("click", () => {
      activeManager = item.manager;
      currentPage = 1;
      switchTab("submissions");
      filterDocuments();
    });

    item.raw.forEach((val, idx) => {
      const cls = idx >= 2 ? "col-num" : idx === 0 ? "col-manager" : "col-org";
      const td = h("td", cls, String(val ?? ""));
      td.dataset.col = String(idx);
      tr.append(td);
    });

    const rateTd = h("td", "col-num");
    rateTd.dataset.col = "6";
    const rateWrap = h("div", "rate-cell");
    const meter = h("progress", "rate-bar");
    meter.max = 100;
    meter.value = Math.round(item.rate);
    rateWrap.append(
      h("span", "", item.qualified > 0 ? item.rate.toFixed(0) + "%" : "—"),
      meter
    );
    rateTd.append(rateWrap);
    tr.append(rateTd);
    frag.append(tr);
  }
  tbody.append(frag);
  syncColumnWidthRules();
  managersTable.replaceChildren(colgroup, thead, tbody);
}

function renderSummaryTable() {
  summaryTable.replaceChildren();
  if (!result || !result.summary) return;
  const hrow = summaryTable.createTHead().insertRow();
  for (const title of ["Metric", "Value"]) {
    const th = h("th", "", title);
    th.scope = "col";
    hrow.append(th);
  }
  const tbody = summaryTable.createTBody();
  for (const [metric, val] of result.summary) {
    const tr = tbody.insertRow();
    tr.insertCell().textContent = metric;
    tr.insertCell().textContent = String(val ?? "");
  }
}

/* Filter & Pagination Listeners */
searchInput.addEventListener("input", () => {
  clearTimeout(searchDebounce);
  searchDebounce = setTimeout(() => {
    currentPage = 1;
    filterDocuments();
  }, 100);
});

for (const [selectEl, storageKey] of [
  [resultFilter, "result-filter"],
  [orgFilter, "org-filter"],
  [phaseFilter, "phase-filter"],
  [dateSelect, "submitted-date"],
]) {
  selectEl.addEventListener("change", () => {
    safeSessionSet(storageKey, selectEl.value);
    currentPage = 1;
    filterDocuments();
  });
}

dateMode.addEventListener("change", () => {
  safeSessionRemove("submitted-date");
  if (result) populateDates("");
  currentPage = 1;
  filterDocuments();
});

pageSizeSelect.addEventListener("change", () => {
  currentPage = 1;
  renderDocumentsTable();
});

prevPageBtn.addEventListener("click", () => {
  if (currentPage > 1) {
    currentPage -= 1;
    renderDocumentsTable();
  }
});

nextPageBtn.addEventListener("click", () => {
  currentPage += 1;
  renderDocumentsTable();
});

managerChip.addEventListener("click", () => {
  activeManager = "";
  currentPage = 1;
  filterDocuments();
});

function resetAllFilters() {
  searchInput.value = "";
  resultFilter.value = "all";
  orgFilter.value = "";
  phaseFilter.value = "";
  dateSelect.value = "";
  activeManager = "";
  for (const key of ["search", "result-filter", "org-filter", "phase-filter", "submitted-date"]) {
    safeSessionRemove(key);
  }
  currentPage = 1;
  filterDocuments();
}

clearFiltersBtn.addEventListener("click", resetAllFilters);
emptyResetBtn.addEventListener("click", resetAllFilters);
managerSearchInput.addEventListener("input", renderManagersTable);

/* Keyboard Shortcuts */
document.addEventListener("keydown", (evt) => {
  const tag = (evt.target && evt.target.tagName) || "";
  const inField = tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT";
  if (evt.key === "/" && !inField && !resultsSection.hidden && activeTab === "submissions") {
    evt.preventDefault();
    searchInput.focus();
    searchInput.select();
  } else if (evt.key === "Escape" && evt.target === searchInput && searchInput.value) {
    searchInput.value = "";
    safeSessionRemove("search");
    currentPage = 1;
    filterDocuments();
  }
});

/* CSV Export */
function escapeCsv(val) {
  const str = String(val ?? "");
  return /[",\r\n]/.test(str) ? '"' + str.replace(/"/g, '""') + '"' : str;
}

const csvRow = (cells) => cells.map(escapeCsv).join(",");

exportCsvBtn.addEventListener("click", () => {
  if (!result) return;
  let filename = "Submissions_filtered.csv";
  let lines = [];
  if (activeTab === "managers") {
    filename = "Managers_summary.csv";
    lines.push(csvRow([...result.manager_headers, "Flawless rate (%)"]));
    for (const item of filteredManagers) {
      lines.push(csvRow([...item.raw, item.qualified > 0 ? item.rate.toFixed(1) : ""]));
    }
  } else if (activeTab === "summary" && result.summary) {
    filename = "Report_summary.csv";
    lines.push("Metric,Value");
    for (const pair of result.summary) lines.push(csvRow(pair));
  } else {
    lines.push(csvRow(visibleDocCols.map((c) => c.label)));
    for (const item of filteredDocs) {
      lines.push(
        csvRow(
          visibleDocCols.map(({ idx }) => (idx === 0 ? item.raw[0] || "Unresolved" : item.raw[idx]))
        )
      );
    }
  }
  const url = URL.createObjectURL(
    new Blob(["\ufeff" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" })
  );
  const a = h("a");
  a.href = url;
  a.download = filename;
  document.body.append(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
});

function renderCompletedReport(data, jobId, allowReapply, appliedNames) {
  result = data;
  canReapply = Boolean(allowReapply);
  lastAppliedNamesKey = Array.isArray(appliedNames)
    ? namesKeyFromList(appliedNames)
    : currentNamesKey();

  qualityBadge.hidden = true;
  qualityText.textContent = "";
  qualityText.hidden = true;
  resultsLoading.hidden = true;

  const metaParts = [];
  if (result.counts) {
    updateKpis(result.counts);
    if (result.counts["Unique documents"] !== undefined) {
      metaParts.push(
        plural(result.counts["Unique documents"], "unique xCCB document")
          .replace(/^\d+/, (m) => Number(m).toLocaleString())
      );
    }
    if (result.counts["Processing seconds"]) {
      metaParts.push("Processed in " + result.counts["Processing seconds"] + "s");
    }
  }
  reportMeta.textContent = metaParts.join(" · ");

  excelLink.hidden = false;
  excelLink.href = "api/jobs/" + jobId + "/excel";
  exportCsvBtn.disabled = false;
  indexReport(result);
  currentPage = 1;
  filterDocuments();
  renderManagersTable();
  renderSummaryTable();
  resultsSection.hidden = false;
  updateConfigSummary();
  updateButtons();
}

async function runReapplyNames() {
  if (!canReapply || !currentJobId || active || reapplyingNames) return;
  reapplyingNames = true;
  namesLoading.hidden = false;
  setNamesStatus("Checking listed names against cached xCCB data…");
  updateButtons();
  try {
    const updated = await api("api/jobs/" + currentJobId + "/names", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Report-Request": "1",
      },
      body: JSON.stringify({ names: namesInput.value }),
    });
    if (updated.result) {
      renderCompletedReport(
        updated.result,
        currentJobId,
        updated.can_reapply,
        updated.applied_names
      );
      const cached = Number(updated.cache_hits || 0);
      const fetched = Number(updated.live_fetches || 0);
      if (fetched === 0) {
        setNamesStatus(
          cached > 0
            ? `Updated from cache (${plural(cached, "cached paper")}, 0 re-queried).`
            : "Updated listed names (0 live queries)."
        );
      } else {
        setNamesStatus(
          `Updated (${cached} cached, ${plural(fetched, "new paper")} queried).`
        );
      }
    }
  } catch (error) {
    setNamesStatus(error.message || "Could not update listed names.", true);
  } finally {
    reapplyingNames = false;
    namesLoading.hidden = true;
    updateButtons();
  }
}

applyNamesBtn.addEventListener("click", runReapplyNames);
function describeActiveJob(job) {
  if (job.state === "queued") {
    return job.queue_position > 1
      ? "Queued · Position " + job.queue_position
      : "Queued · Waiting for Windows worker…";
  }
  if (job.stage === "starting" || job.stage === "reading") {
    return "Reading workbook & checking eligibility…";
  }
  if (job.stage === "organizations") {
    return "Resolving manager organizations…";
  }
  if (job.total > 0) {
    const pct = Math.min(100, Math.round((job.processed / job.total) * 100));
    return `Checking live xCCB Actions · ${job.processed.toLocaleString()} of ${job.total.toLocaleString()} (${pct}%)`;
  }
  return `Processing · ${job.processed.toLocaleString()} submissions checked`;
}

function applyLivePartial(job) {
  const partial = job.partial;
  if (!partial) return;
  const incoming = Array.isArray(partial.documents) ? partial.documents : [];
  const offset = typeof partial.doc_offset === "number" ? partial.doc_offset : 0;
  if (offset === 0) {
    liveDocuments = incoming.slice();
  } else if (offset === liveDocuments.length) {
    if (incoming.length) liveDocuments.push(...incoming);
  } else if (offset < liveDocuments.length) {
    liveDocuments = liveDocuments.slice(0, offset).concat(incoming);
  }
  liveDocOffset = liveDocuments.length;

  const statusText = describeActiveJob(job);
  result = {
    status: statusText,
    document_headers: partial.document_headers || [],
    manager_headers: partial.manager_headers || [],
    documents: liveDocuments,
    managers: Array.isArray(partial.managers) ? partial.managers : [],
    summary: [],
    counts: job.counts || {},
    _live: true,
  };

  qualityBadge.textContent = "Processing…";
  qualityBadge.className = "badge badge-info";
  qualityBadge.hidden = false;
  qualityText.textContent = statusText;
  qualityText.hidden = false;
  reportMeta.textContent = "Live results — rows populate as each submission finishes";
  resultsLoading.hidden = false;
  excelLink.hidden = true;
  exportCsvBtn.disabled = liveDocuments.length === 0;

  indexReport(result, { live: true });
  filterDocuments();
  renderManagersTable();
  resultsSection.hidden = false;
}

async function follow(id, revision = -1) {
  if (!active || (currentJobId && currentJobId !== id)) return;
  currentJobId = id;
  clearTimeout(followTimer);
  followTimer = null;
  const baseUrl = "api/jobs/" + id;
  const pollUrl =
    revision >= 0
      ? `${baseUrl}?revision=${revision}&wait=8&doc_offset=${liveDocOffset}`
      : `${baseUrl}?doc_offset=${liveDocOffset}`;
  pollAbort = new AbortController();
  progressPanel.hidden = false;
  showError("");

  try {
    const job = await api(pollUrl, { signal: pollAbort.signal });
    if (job.counts && Object.keys(job.counts).length) updateKpis(job.counts);
    if (job.state === "queued" || job.state === "running") {
      if (!elapsedTimer) startElapsedClock(job.elapsed || 0);
      jobStatus.textContent = describeActiveJob(job);
      if (job.total > 0 && job.stage === "checking") {
        setProgressDeterminate(job.processed, job.total);
      } else {
        setProgressIndeterminate();
      }
      if (job.partial) applyLivePartial(job);
      const nextRev = typeof job.revision === "number" ? job.revision : revision;
      followTimer = setTimeout(() => follow(id, nextRev), revision < 0 ? 150 : 50);
      return;
    }

    stopJobUi(job.state !== "complete" || !job.result);
    liveDocOffset = 0;
    liveDocuments = [];
    resultsLoading.hidden = true;

    let autoSyncNames = false;
    if (job.state === "complete" && job.result) {
      renderCompletedReport(job.result, id, job.can_reapply, job.applied_names);
      setWorkspaceCollapsed(true);
      autoSyncNames = Boolean(
        canReapply && currentNamesKey() !== lastAppliedNamesKey
      );
    } else if (job.message) {
      if (!resultsSection.hidden && result && result._live) {
        qualityBadge.textContent = job.state === "cancelled" ? "Cancelled" : "Failed";
        qualityBadge.className = "badge badge-no";
        qualityBadge.hidden = false;
        qualityText.textContent = job.message;
        qualityText.hidden = false;
        reportMeta.textContent = "";
      }
      showError(job.message);
    }
    active = false;
    updateButtons();
    refreshAvailability();
    if (autoSyncNames) runReapplyNames();
    return;
  } catch (error) {
    if (error.name === "AbortError") return;
    if (error.status !== 404) {
      jobStatus.textContent = error.message + " — retrying…";
      followTimer = setTimeout(() => follow(id, revision), 3000);
      return;
    }
    stopJobUi(true);
    resultsLoading.hidden = true;
    showError(error.message);
  }
  active = false;
  updateButtons();
  refreshAvailability();
}

cancelBtn.addEventListener("click", async () => {
  if (!currentJobId) return;
  const id = currentJobId;
  active = false;
  cancelBtn.disabled = true;
  clearTimeout(followTimer);
  followTimer = null;
  if (pollAbort) pollAbort.abort();
  stopJobUi(true);
  resultsLoading.hidden = true;
  liveDocOffset = 0;
  liveDocuments = [];
  if (!resultsSection.hidden && result && result._live) {
    qualityBadge.textContent = "Cancelled";
    qualityBadge.className = "badge badge-no";
    qualityBadge.hidden = false;
    qualityText.textContent = "Report cancelled.";
    qualityText.hidden = false;
    reportMeta.textContent = "";
  }
  try {
    await api("api/jobs/" + id + "/cancel", {
      method: "POST",
      headers: { "X-Report-Request": "1" },
    });
  } catch {
    /* Job may have already finished */
  }
  cancelBtn.disabled = false;
  showError("Report cancelled.");
  updateButtons();
  refreshAvailability();
});

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  validateSelectedFile();
  const file = manualFile;
  const staged = !file ? stagedUpload : null;
  if (!file && !staged && canReapply && currentJobId) {
    runReapplyNames();
    return;
  }
  if (!fileValid || (!file && !staged)) {
    dropzone.dataset.invalid = "true";
    fileMeta.textContent = "Fetch the latest report or choose an .xlsx workbook before processing.";
    fileMeta.hidden = false;
    return;
  }

  // Capture values before disabling inputs (disabled inputs are excluded by FormData(form)).
  const namesValue = namesInput.value;
  const useChunked = file && file.size > uploadChunkSize;
  let formData = null;
  if (file && !useChunked) {
    formData = new FormData();
    formData.append("workbook", file, file.name);
    formData.append("names", namesValue);
  }

  active = true;
  canReapply = false;
  processedSourceLabel = file ? file.name : staged ? staged.filename : "";
  setNamesStatus("");
  updateButtons();
  showError("");
  progressPanel.hidden = false;
  setProgressIndeterminate();
  jobStatus.textContent = staged ? "Starting report…" : "Uploading workbook…";
  startElapsedClock(0);

  try {
    const onUploadProgress = (loaded, total) => {
      setProgressDeterminate(loaded, total);
      jobStatus.textContent = "Uploading workbook… " + Math.round((loaded / total) * 100) + "%";
    };
    let job;
    if (staged) {
      job = await api("api/uploads/" + staged.upload_id + "/complete", {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Report-Request": "1" },
        body: JSON.stringify({ names: namesValue }),
      });
      stagedUpload = null;
      validateSelectedFile();
    } else {
      job = useChunked
        ? await uploadJobChunked(file, namesValue, onUploadProgress)
        : await uploadJob(formData, onUploadProgress);
    }
    resultsSection.hidden = true;
    kpiSection.hidden = true;
    result = null;
    liveDocOffset = 0;
    liveDocuments = [];
    currentPage = 1;
    summaryTable.replaceChildren();
    setProgressIndeterminate();
    safeSessionSet("job", job.id);
    currentJobId = job.id;
    follow(job.id, -1);
  } catch (error) {
    stopJobUi(false);
    showError(error.message);
    active = false;
    updateButtons();
  }
});

/* Core Startup */
syncColumnWidthRules();
updateConfigSummary();
validateSelectedFile();
refreshAvailability();
setInterval(refreshAvailability, 10000);
if (currentJobId) follow(currentJobId, -1);
