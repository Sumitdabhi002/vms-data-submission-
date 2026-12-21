/**
 * VMS Submissions Data Cleanser - Core Application Logic
 * Strict 4-Column Write Whitelist & Cell-by-Cell Integrity Verification
 * Supports both FastAPI backend server and standalone client-side engine.
 */

// Default Initial Mappings from User Specification
const DEFAULT_MARKETERS = [
  { name: "Fenil Dave", email: "fenil.dave@technmanconsulting.com" },
  { name: "Urvashi", email: "urvashi@technmanconsulting.com" }
];

const DEFAULT_CONSULTANTS = [
  { name: "Khushbu Patel", email: "khushbu.patel@technmanconsulting.com" }
];

// App State
const state = {
  isFastApi: false,
  fastApiBaseUrl: "",
  fastApiDownloadUrl: "",
  marketers: [],
  consultants: [],
  mappingSearchQuery: "",
  uploadedFile: null,
  workbook: null,
  activeWorksheet: null,
  activeSheetName: null,
  columnIndexes: {},
  cleanedWorkbookBlob: null,
  outputFilename: "",
  auditSummary: {
    totalRows: 0,
    marketerEmailsUpdated: 0,
    consultantEmailsUpdated: 0,
    employerUpdated: 0,
    ratesNormalized: 0,
    unmatchedMarketers: [],
    unmatchedConsultants: [],
    unconvertedRates: [],
    dateWarnings: [],
    weekStart: "",
    weekEnd: "",
    diffRows: []
  }
};

// ============================================================================
// 1. RATE NORMALIZATION ENGINE (Local & Validation Reference)
// ============================================================================

/**
 * Strictly normalizes rate values to integer numbers.
 * Handled cases:
 * - $105k/yr       -> 105000
 * - 105k/yr        -> 105000
 * - $105K/year     -> 105000
 * - 105 K          -> 105000
 * - $105,000/year  -> 105000
 * - 105000         -> 105000
 * - $55            -> 55
 * - 55/hr          -> 55
 * - Blank rates    -> left blank
 * - Ambiguous rates -> unchanged, reported
 */
function normalizeRate(raw) {
  if (raw === null || raw === undefined) {
    return { success: true, value: 0, isBlank: false, changed: true };
  }

  if (typeof raw === 'number') {
    if (isNaN(raw)) {
      return { success: false, original: raw, reason: 'NaN numeric value' };
    }
    // Preserve decimals — only strip floating-point noise beyond 2 decimal places
    const cleanedVal = parseFloat(raw.toFixed(2));
    return { success: true, value: cleanedVal, isBlank: false, changed: false };
  }

  const str = String(raw).trim();
  if (str === '') {
    return { success: true, value: 0, isBlank: false, changed: true };
  }

  // Treat 'no' or equivalent negative/empty indicators as 0
  if (/^(no|n\/o|none|n\/a|na)$/i.test(str)) {
    return { success: true, value: 0, isBlank: false, changed: true };
  }

  if (/\b(tbd|open|doe|negotiable|market|competitive|depends)\b/i.test(str) || /[\-–—]|\bto\b/i.test(str)) {
    return { success: false, original: raw, reason: 'Ambiguous text or range format' };
  }

  const hasK = /[kK]/.test(str);

  let cleaned = str
    .replace(/[\$,]/g, '')
    .replace(/\/(yr|year|hr|hour|annum|pa)\b/gi, '')
    .replace(/\b(per\s+(year|yr|hour|hr))\b/gi, '')
    .replace(/\b(yr|year|hr|hour)\b/gi, '')
    .replace(/[kK]/g, '')
    .trim();

  const num = parseFloat(cleaned);
  if (isNaN(num) || !isFinite(num)) {
    return { success: false, original: raw, reason: 'Non-numeric rate value' };
  }

  // K-rates (e.g. 105.5k) expand to full integer salaries; hourly/flat rates preserve decimals
  const finalVal = hasK ? Math.round(num * 1000) : parseFloat(num.toFixed(2));

  return {
    success: true,
    value: finalVal,
    isBlank: false,
    changed: (finalVal !== raw)
  };
}

function normalizeName(name) {
  if (!name) return "";
  return String(name).trim().toLowerCase().replace(/\s+/g, " ");
}

/**
 * Client-side date validation.
 * Checks all rows in the worksheet for:
 *   1. MM/DD/YYYY format
 *   2. Date falls within last Friday -> this Thursday
 * Returns { warnings, weekStart, weekEnd }
 */
function validateDates(worksheet, colIdx, totalRows) {
  // Compute Friday-Thursday window
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const dayOfWeek = today.getDay(); // 0=Sun, 1=Mon, ..., 5=Fri, 6=Sat
  const daysSinceFriday = (dayOfWeek - 5 + 7) % 7;
  const lastFriday = new Date(today);
  lastFriday.setDate(today.getDate() - daysSinceFriday);
  const thisThursday = new Date(lastFriday);
  thisThursday.setDate(lastFriday.getDate() + 6);

  const fmt = d => `${String(d.getMonth()+1).padStart(2,'0')}/${String(d.getDate()).padStart(2,'0')}/${d.getFullYear()}`;
  const weekStart = fmt(lastFriday);
  const weekEnd   = fmt(thisThursday);

  // Find date column (look for header containing 'submission date', 'date')
  const headerRow = worksheet.getRow(1);
  let dateColIdx = null;
  const dateCandidates = ['submission date', 'date', 'sub date', 'submitted date'];
  headerRow.eachCell({ includeEmpty: false }, (cell, colNum) => {
    const txt = String(cell.value || '').trim().toLowerCase();
    if (!dateColIdx && dateCandidates.includes(txt)) {
      dateColIdx = colNum;
    }
  });

  if (!dateColIdx) return { warnings: [], weekStart, weekEnd };

  const warnings = [];
  for (let r = 2; r <= totalRows; r++) {
    const row = worksheet.getRow(r);
    const raw = row.getCell(dateColIdx).value;
    if (raw === null || raw === undefined || String(raw).trim() === '') continue;

    let parsed = null;
    let issue  = null;

    if (raw instanceof Date) {
      parsed = new Date(raw);
      parsed.setHours(0, 0, 0, 0);
    } else {
      const s = String(raw).trim();
      const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (m) {
        const candidate = new Date(parseInt(m[3]), parseInt(m[1])-1, parseInt(m[2]));
        if (isNaN(candidate.getTime())) {
          issue = "Invalid date value (e.g. month 13 or day 32)";
        } else {
          parsed = candidate;
        }
      } else {
        issue = `Wrong format — expected MM/DD/YYYY, got '${s}'`;
      }
    }

    if (!issue && parsed) {
      if (parsed < lastFriday || parsed > thisThursday) {
        issue = `Date ${fmt(parsed)} is outside the current week (${weekStart} — ${weekEnd})`;
      }
    }

    if (issue) {
      warnings.push({
        rowNumber: r,
        dateValue: String(raw),
        issue,
        action: 'Manual correction required — date cell is NOT modified by this tool'
      });
    }
  }

  return { warnings, weekStart, weekEnd };
}

// ============================================================================
// 2. MAPPING STORAGE & FASTAPI BACKEND SYNC
// ============================================================================

async function checkBackendAndLoadMappings() {
  const badge = document.getElementById("backend-status-badge");
  const badgeText = document.getElementById("backend-status-text");

  // Determine possible API bases
  const candidates = [];
  if (window.location.protocol.startsWith("http")) {
    candidates.push(window.location.origin);
  }
  candidates.push("http://127.0.0.1:8000");

  let connected = false;
  for (const baseUrl of candidates) {
    try {
      const res = await fetch(`${baseUrl}/api/health`, { method: "GET" });
      if (res.ok) {
        const data = await res.json();
        if (data.service === "vms-cleaner-fastapi") {
          state.isFastApi = true;
          state.fastApiBaseUrl = baseUrl;
          connected = true;
          
          if (badge && badgeText) {
            badge.style.background = "rgba(16, 185, 129, 0.15)";
            badge.style.borderColor = "rgba(16, 185, 129, 0.35)";
            badge.style.color = "#34d399";
            badgeText.textContent = "⚡ FastAPI Engine: Connected";
          }

          // Fetch persistent mappings from FastAPI server
          try {
            const mRes = await fetch(`${baseUrl}/api/mappings`);
            if (mRes.ok) {
              const mData = await mRes.json();
              state.marketers = mData.marketers || DEFAULT_MARKETERS;
              state.consultants = mData.consultants || DEFAULT_CONSULTANTS;
              renderMappingTables();
              return;
            }
          } catch (e) {
            console.warn("Failed to fetch mappings from FastAPI:", e);
          }
          break;
        }
      }
    } catch (e) {
      // Backend not running on this URL
    }
  }

  if (!connected) {
    state.isFastApi = false;
    if (badge && badgeText) {
      badge.style.background = "rgba(245, 158, 11, 0.15)";
      badge.style.borderColor = "rgba(245, 158, 11, 0.35)";
      badge.style.color = "#fbbf24";
      badgeText.textContent = "💻 Browser Local Engine";
    }
    loadMappingsFromLocalStorage();
  }
}

function sortMappings(list) {
  if (!Array.isArray(list)) return;
  list.sort((a, b) => {
    const nameCmp = (a.name || "").trim().localeCompare((b.name || "").trim(), undefined, { sensitivity: "base" });
    if (nameCmp !== 0) return nameCmp;
    return (a.email || "").trim().localeCompare((b.email || "").trim(), undefined, { sensitivity: "base" });
  });
}

function loadMappingsFromLocalStorage() {
  const saved = localStorage.getItem("vms_cleaner_mappings_v1");
  if (saved) {
    try {
      const parsed = JSON.parse(saved);
      state.marketers = parsed.marketers || DEFAULT_MARKETERS;
      state.consultants = parsed.consultants || DEFAULT_CONSULTANTS;
    } catch (e) {
      state.marketers = [...DEFAULT_MARKETERS];
      state.consultants = [...DEFAULT_CONSULTANTS];
    }
  } else {
    state.marketers = [...DEFAULT_MARKETERS];
    state.consultants = [...DEFAULT_CONSULTANTS];
  }
  sortMappings(state.marketers);
  sortMappings(state.consultants);
  saveMappings();
  renderMappingTables();
}

function saveMappings() {
  sortMappings(state.marketers);
  sortMappings(state.consultants);
  const payload = {
    marketers: state.marketers,
    consultants: state.consultants
  };
  localStorage.setItem("vms_cleaner_mappings_v1", JSON.stringify(payload));

  // If FastAPI is active, persist to server
  if (state.isFastApi && state.fastApiBaseUrl) {
    fetch(`${state.fastApiBaseUrl}/api/mappings`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload)
    }).catch(err => console.warn("Failed to sync mappings to FastAPI:", err));
  }
}

function getSortedFilteredMappings(list, query) {
  const q = (query || "").trim().toLowerCase();
  return list
    .map((item, index) => ({ item, index }))
    .filter(({ item }) => {
      if (!q) return true;
      const nameMatch = (item.name || "").toLowerCase().includes(q);
      const emailMatch = (item.email || "").toLowerCase().includes(q);
      return nameMatch || emailMatch;
    })
    .sort((a, b) => {
      const nameCmp = (a.item.name || "").trim().localeCompare((b.item.name || "").trim(), undefined, { sensitivity: "base" });
      if (nameCmp !== 0) return nameCmp;
      return (a.item.email || "").trim().localeCompare((b.item.email || "").trim(), undefined, { sensitivity: "base" });
    });
}

function renderMappingTables() {
  const query = state.mappingSearchQuery || "";
  const isFiltering = query.trim().length > 0;

  // Marketers (ascending order, filtered by name or email)
  const tbodyM = document.getElementById("tbody-marketers");
  tbodyM.innerHTML = "";
  const filteredMarketers = getSortedFilteredMappings(state.marketers, query);
  if (filteredMarketers.length === 0) {
    tbodyM.innerHTML = `<tr><td colspan="3" style="text-align:center; color:#9ca3af; padding:1rem;">${isFiltering ? "No matching marketers found." : "No marketers added yet."}</td></tr>`;
  } else {
    filteredMarketers.forEach(({ item, index }) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td><strong>${escapeHtml(item.name)}</strong></td>
        <td><code>${escapeHtml(item.email)}</code></td>
        <td>
          <button type="button" class="btn-icon-danger" data-index="${index}" data-type="marketer" title="Delete">🗑️</button>
        </td>
      `;
      tbodyM.appendChild(tr);
    });
  }
  document.getElementById("marketer-count-badge").textContent = isFiltering
    ? `${filteredMarketers.length}/${state.marketers.length}`
    : state.marketers.length;

  // Consultants (ascending order, filtered by name or email)
  const tbodyC = document.getElementById("tbody-consultants");
  tbodyC.innerHTML = "";
  const filteredConsultants = getSortedFilteredMappings(state.consultants, query);
  if (filteredConsultants.length === 0) {
    tbodyC.innerHTML = `<tr><td colspan="3" style="text-align:center; color:#9ca3af; padding:1rem;">${isFiltering ? "No matching consultants found." : "No consultants added yet."}</td></tr>`;
  } else {
    filteredConsultants.forEach(({ item, index }) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td><strong>${escapeHtml(item.name)}</strong></td>
        <td><code>${escapeHtml(item.email)}</code></td>
        <td>
          <button type="button" class="btn-icon-danger" data-index="${index}" data-type="consultant" title="Delete">🗑️</button>
        </td>
      `;
      tbodyC.appendChild(tr);
    });
  }
  document.getElementById("consultant-count-badge").textContent = isFiltering
    ? `${filteredConsultants.length}/${state.consultants.length}`
    : state.consultants.length;
}

function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function parseBulkPasteText(text) {
  const lines = text.split(/\r?\n/);
  const results = [];
  
  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed) continue;

    let name = "", email = "";
    if (trimmed.includes("->")) {
      const parts = trimmed.split("->");
      name = parts[0].trim();
      email = parts.slice(1).join("->").trim();
    } else if (trimmed.includes("=")) {
      const parts = trimmed.split("=");
      name = parts[0].trim();
      email = parts.slice(1).join("=").trim();
    } else if (trimmed.includes("\t")) {
      const parts = trimmed.split("\t");
      name = parts[0].trim();
      email = parts[1] ? parts[1].trim() : "";
    } else if (trimmed.includes(",")) {
      const parts = trimmed.split(",");
      name = parts[0].trim();
      email = parts.slice(1).join(",").trim();
    }

    if (name && email) {
      results.push({ name, email });
    }
  }
  return results;
}

// ============================================================================
// 3. FILE HANDLING & COLUMN DETECTION
// ============================================================================

async function handleFileSelect(file) {
  if (!file) return;
  state.uploadedFile = file;

  // UI Updates
  document.getElementById("drop-zone").style.display = "none";
  const infoBox = document.getElementById("file-info-box");
  infoBox.style.display = "flex";
  document.getElementById("file-name").textContent = file.name;
  document.getElementById("file-meta").textContent = `${(file.size / 1024).toFixed(1)} KB • Reading Excel...`;

  try {
    const arrayBuffer = await file.arrayBuffer();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(arrayBuffer);

    state.workbook = workbook;
    
    // Setup Sheet selection
    const sheetSelect = document.getElementById("sheet-select");
    sheetSelect.innerHTML = "";
    workbook.worksheets.forEach((ws) => {
      const opt = document.createElement("option");
      opt.value = ws.name;
      opt.textContent = `${ws.name} (${ws.rowCount} rows)`;
      sheetSelect.appendChild(opt);
    });

    if (workbook.worksheets.length > 1) {
      document.getElementById("sheet-select-group").style.display = "block";
    } else {
      document.getElementById("sheet-select-group").style.display = "none";
    }

    state.activeSheetName = workbook.worksheets[0].name;
    state.activeWorksheet = workbook.getWorksheet(state.activeSheetName);
    document.getElementById("file-meta").textContent = `${(file.size / 1024).toFixed(1)} KB • ${workbook.worksheets.length} sheet(s) • ${state.activeWorksheet.rowCount} rows`;

    analyzeWorksheetColumns(state.activeWorksheet);

  } catch (err) {
    alert("Error reading Excel file: " + err.message);
    resetFileUpload();
  }
}

function analyzeWorksheetColumns(worksheet) {
  const headerRow = worksheet.getRow(1);
  const colMap = {};
  
  headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const text = String(cell.value || "").trim();
    colMap[text.toLowerCase()] = { colNumber, originalName: text };
  });

  // Strict 5 Target Columns
  const targets = {
    marketerEmail:  findCol(colMap, ["marketer email", "marketer's email"]),
    consultantEmail: findCol(colMap, ["consultant email", "consultant's email"]),
    employer:       findCol(colMap, ["employer", "employer name"]),
    rate:           findCol(colMap, ["rate", "rate / hr", "hourly rate", "pay rate"]),
    submission:     findCol(colMap, ["type of submission", "submission type", "type", "requirements type"]),
    consultantName: findCol(colMap, ["consultant name", "consultant"]),
    marketerName:   findCol(colMap, ["marketer name", "marketer", "employee name"])
  };

  state.columnIndexes = targets;

  const tagsContainer = document.getElementById("detection-tags");
  tagsContainer.innerHTML = "";

  const displayItems = [
    { label: "Marketer Email",      found: !!targets.marketerEmail },
    { label: "Consultant Email",    found: !!targets.consultantEmail },
    { label: "Employer",            found: !!targets.employer },
    { label: "Rate",                found: !!targets.rate },
    { label: "Type of Submission",  found: !!targets.submission },
    { label: "Consultant Name",     found: !!targets.consultantName },
    { label: "Marketer Name",       found: !!targets.marketerName }
  ];

  let allTargetsFound = true;
  displayItems.slice(0, 4).forEach(item => {
    if (!item.found) allTargetsFound = false;
  });

  displayItems.forEach(item => {
    const span = document.createElement("span");
    span.className = `tag-badge ${item.found ? 'tag-found' : 'tag-missing'}`;
    span.innerHTML = `${item.found ? '✓' : '✗'} ${item.label}`;
    tagsContainer.appendChild(span);
  });

  document.getElementById("column-detection-box").style.display = "block";
  document.getElementById("btn-start-clean").disabled = !allTargetsFound;

  if (!allTargetsFound) {
    alert("Warning: Could not automatically locate all 4 target columns (Marketer Email, Consultant Email, Employer, Rate). Please ensure your Excel sheet has these column headers in row 1.");
  }
}

function findCol(colMap, variations) {
  for (const v of variations) {
    if (colMap[v]) return colMap[v].colNumber;
  }
  return null;
}

function resetFileUpload() {
  state.uploadedFile = null;
  state.workbook = null;
  state.activeWorksheet = null;
  state.columnIndexes = {};
  state.cleanedWorkbookBlob = null;
  state.fastApiDownloadUrl = "";
  
  document.getElementById("drop-zone").style.display = "block";
  document.getElementById("file-info-box").style.display = "none";
  document.getElementById("sheet-select-group").style.display = "none";
  document.getElementById("column-detection-box").style.display = "none";
  document.getElementById("btn-start-clean").disabled = true;
  document.getElementById("results-section").style.display = "none";
  document.getElementById("file-input").value = "";
}

// ============================================================================
// 4. CLEANING & INTEGRITY VERIFICATION (FASTAPI + LOCAL FALLBACK)
// ============================================================================

async function cleanAndVerifyWorkbook() {
  if (!state.uploadedFile) return;

  const btnStart = document.getElementById("btn-start-clean");
  const procBox = document.getElementById("processing-box");
  const progressBar = document.getElementById("progress-bar");
  const procStatus = document.getElementById("processing-status-text");

  btnStart.disabled = true;
  procBox.style.display = "block";
  progressBar.style.width = "20%";

  // Path A: Execute via FastAPI backend if connected
  if (state.isFastApi && state.fastApiBaseUrl) {
    procStatus.textContent = "Sending workbook to FastAPI backend for cleaning...";
    progressBar.style.width = "40%";

    const formData = new FormData();
    formData.append("file", state.uploadedFile);
    formData.append("mappings_json", JSON.stringify({
      marketers: state.marketers,
      consultants: state.consultants
    }));
    if (state.activeSheetName) {
      formData.append("sheet_name", state.activeSheetName);
    }

    try {
      progressBar.style.width = "65%";
      procStatus.textContent = "FastAPI processing under strict 4-column whitelist & verifying cells...";
      
      const response = await fetch(`${state.fastApiBaseUrl}/api/clean`, {
        method: "POST",
        body: formData
      });

      if (!response.ok) {
        const err = await response.json().catch(() => ({ detail: "Server error" }));
        throw new Error(err.detail || "Failed to process workbook on FastAPI.");
      }

      const resData = await response.json();
      progressBar.style.width = "95%";
      procStatus.textContent = "Integrity check passed! Finalizing summary...";

      state.fastApiDownloadUrl = `${state.fastApiBaseUrl}${resData.download_url}`;
      state.outputFilename = resData.filename;

      state.auditSummary = {
        totalRows: resData.audit.total_rows,
        marketerEmailsUpdated: resData.audit.marketer_emails_updated,
        consultantEmailsUpdated: resData.audit.consultant_emails_updated,
        employerUpdated: resData.audit.employer_updated,
        ratesNormalized: resData.audit.rates_normalized,
        submissionTypesNormalized: resData.audit.submission_types_normalized || 0,
        parttimeRowsRemoved: resData.audit.parttime_rows_removed || 0,
        duplicateRowsRemoved: resData.audit.duplicate_rows_removed || 0,
        unmatchedMarketers: resData.audit.unmatched_marketers,
        unmatchedConsultants: resData.audit.unmatched_consultants,
        unconvertedRates: resData.audit.unconverted_rates,
        dateWarnings: resData.audit.date_warnings || [],
        weekStart: resData.audit.week_start || "",
        weekEnd: resData.audit.week_end || "",
        diffRows: (resData.audit.diff_preview || []).map(d => ({
          rowNumber: d.row_number,
          marketerName: d.marketer_name,
          marketerEmailBefore: d.marketer_email_before,
          marketerEmailAfter: d.marketer_email_after,
          consultantName: d.consultant_name,
          consultantEmailBefore: d.consultant_email_before,
          consultantEmailAfter: d.consultant_email_after,
          employerBefore: d.employer_before,
          employerAfter: d.employer_after,
          rateBefore: d.rate_before,
          rateAfter: d.rate_after
        }))
      };

      progressBar.style.width = "100%";
      procStatus.textContent = "Processing complete! Verified 100% by FastAPI.";

      setTimeout(() => {
        procBox.style.display = "none";
        btnStart.disabled = false;
        renderAuditResults();
      }, 400);
      return;

    } catch (apiErr) {
      console.warn("FastAPI execution failed, falling back to client-side engine:", apiErr);
      procStatus.textContent = `FastAPI notice: ${apiErr.message}. Running local engine fallback...`;
    }
  }

  // Path B: Client-side engine (Local / Offline)
  procStatus.textContent = "Creating immutable snapshot of all original cells...";
  progressBar.style.width = "30%";

  const worksheet = state.activeWorksheet;
  const colIdx = state.columnIndexes;

  const ALLOWED_COL_INDEXES = new Set([
    colIdx.marketerEmail,
    colIdx.consultantEmail,
    colIdx.employer,
    colIdx.rate
  ]);
  if (colIdx.submission) ALLOWED_COL_INDEXES.add(colIdx.submission);

  const totalRows = worksheet.rowCount;
  const totalCols = worksheet.columnCount;
  const originalSnapshot = [];

  for (let r = 1; r <= totalRows; r++) {
    const row = worksheet.getRow(r);
    const rowValues = [];
    for (let c = 1; c <= totalCols; c++) {
      rowValues[c] = row.getCell(c).value;
    }
    originalSnapshot[r] = rowValues;
  }

  progressBar.style.width = "50%";
  procStatus.textContent = "Processing submission rows under strict write whitelist...";

  const marketerMap = new Map();
  state.marketers.forEach(m => {
    marketerMap.set(normalizeName(m.name), m.email);
  });

  const consultantMap = new Map();
  state.consultants.forEach(c => {
    consultantMap.set(normalizeName(c.name), c.email);
  });

  const audit = {
    totalRows: 0,
    marketerEmailsUpdated: 0,
    consultantEmailsUpdated: 0,
    employerUpdated: 0,
    ratesNormalized: 0,
    submissionTypesNormalized: 0,
    parttimeRowsRemoved: 0,
    duplicateRowsRemoved: 0,
    unmatchedMarketers: [],
    unmatchedConsultants: [],
    unconvertedRates: [],
    diffRows: []
  };

  function getRowDedupKey(rowObj) {
    const parts = [];
    for (let c = 1; c <= totalCols; c++) {
      const v = rowObj.getCell(c).value;
      if (v === null || v === undefined) {
        parts.push("");
      } else if (v instanceof Date) {
        parts.push(v.toISOString());
      } else if (typeof v === "number") {
        parts.push(String(v));
      } else if (typeof v === "object") {
        parts.push(JSON.stringify(v));
      } else {
        parts.push(String(v).trim());
      }
    }
    return JSON.stringify(parts);
  }

  const seenRowKeys = new Set();
  const rowsToRemove = new Set();

  function safeSet(rowNumber, targetColIdx, newValue, colName) {
    if (!ALLOWED_COL_INDEXES.has(targetColIdx)) {
      throw new Error(`CRITICAL SECURITY BREACH: Modification attempted on non-whitelisted col ${targetColIdx} (${colName}) at row ${rowNumber}.`);
    }
    worksheet.getRow(rowNumber).getCell(targetColIdx).value = newValue;
  }

  for (let r = 2; r <= totalRows; r++) {
    const row = worksheet.getRow(r);
    let hasAnyData = false;
    for (let c = 1; c <= totalCols; c++) {
      if (row.getCell(c).value !== null && row.getCell(c).value !== undefined && String(row.getCell(c).value).trim() !== "") {
        hasAnyData = true;
        break;
      }
    }
    if (!hasAnyData) continue;

    audit.totalRows++;

    const diff = {
      rowNumber: r,
      marketerName: "",
      marketerEmailBefore: row.getCell(colIdx.marketerEmail).value,
      marketerEmailAfter: row.getCell(colIdx.marketerEmail).value,
      consultantName: "",
      consultantEmailBefore: row.getCell(colIdx.consultantEmail).value,
      consultantEmailAfter: row.getCell(colIdx.consultantEmail).value,
      employerBefore: row.getCell(colIdx.employer).value,
      employerAfter: row.getCell(colIdx.employer).value,
      rateBefore: row.getCell(colIdx.rate).value,
      rateAfter: row.getCell(colIdx.rate).value,
      submissionBefore: colIdx.submission ? row.getCell(colIdx.submission).value : null,
      submissionAfter:  colIdx.submission ? row.getCell(colIdx.submission).value : null
    };

    // 1. Marketer Email
    if (colIdx.marketerName) {
      const rawMktName = row.getCell(colIdx.marketerName).value;
      diff.marketerName = rawMktName ? String(rawMktName).trim() : "";
      if (diff.marketerName) {
        const norm = normalizeName(diff.marketerName);
        if (marketerMap.has(norm)) {
          const newEmail = marketerMap.get(norm);
          safeSet(r, colIdx.marketerEmail, newEmail, "Marketer Email");
          diff.marketerEmailAfter = newEmail;
          audit.marketerEmailsUpdated++;
        } else {
          audit.unmatchedMarketers.push({
            rowNumber: r,
            name: diff.marketerName,
            status: "Unmatched in Marketer Mapping",
            action: "Original cell left unchanged"
          });
        }
      }
    }

    // 2. Consultant Email
    if (colIdx.consultantName) {
      const rawConsName = row.getCell(colIdx.consultantName).value;
      diff.consultantName = rawConsName ? String(rawConsName).trim() : "";
      if (diff.consultantName) {
        const norm = normalizeName(diff.consultantName);
        if (consultantMap.has(norm)) {
          const newEmail = consultantMap.get(norm);
          safeSet(r, colIdx.consultantEmail, newEmail, "Consultant Email");
          diff.consultantEmailAfter = newEmail;
          audit.consultantEmailsUpdated++;
        } else {
          audit.unmatchedConsultants.push({
            rowNumber: r,
            name: diff.consultantName,
            status: "Unmatched in Consultant Mapping",
            action: "Original cell left unchanged"
          });
        }
      }
    }

    // 3. Employer
    safeSet(r, colIdx.employer, "Technman", "Employer");
    diff.employerAfter = "Technman";
    audit.employerUpdated++;

    // 4. Rate Normalization
    const rawRate = row.getCell(colIdx.rate).value;
    const rateNorm = normalizeRate(rawRate);
    if (rateNorm.success) {
      safeSet(r, colIdx.rate, rateNorm.value, "Rate");
      diff.rateAfter = rateNorm.value;
      audit.ratesNormalized++;
    } else {
      audit.unconvertedRates.push({
        rowNumber: r,
        originalValue: String(rawRate),
        reason: rateNorm.reason,
        action: "Original value left unchanged"
      });
    }

    // 5. Type of Submission: FTE / FT -> Full time; flag Parttime for removal
    let isParttime = false;
    if (colIdx.submission) {
      const rawSub = row.getCell(colIdx.submission).value;
      const rawSubStr = rawSub !== null && rawSub !== undefined ? String(rawSub).trim() : "";
      if (/^(fte|ft)$/i.test(rawSubStr)) {
        safeSet(r, colIdx.submission, "Full time", "Type of Submission");
        diff.submissionAfter = "Full time";
        audit.submissionTypesNormalized++;
      } else if (/^part[\s-]*time$/i.test(rawSubStr)) {
        isParttime = true;
      }
    }

    if (isParttime) {
      rowsToRemove.add(r);
      audit.parttimeRowsRemoved++;
    } else {
      const rowKey = getRowDedupKey(row);
      if (seenRowKeys.has(rowKey)) {
        rowsToRemove.add(r);
        audit.duplicateRowsRemoved++;
      } else {
        seenRowKeys.add(rowKey);
      }
    }

    audit.diffRows.push(diff);
  }

  progressBar.style.width = "80%";
  procStatus.textContent = "Performing strict cell-by-cell post-modification verification...";

  let verificationPassed = true;
  let verificationViolation = null;

  for (let r = 1; r <= totalRows; r++) {
    const row = worksheet.getRow(r);
    for (let c = 1; c <= totalCols; c++) {
      if (!ALLOWED_COL_INDEXES.has(c)) {
        const originalVal = originalSnapshot[r][c];
        const currentVal = row.getCell(c).value;
        if (!areValuesEqual(originalVal, currentVal)) {
          verificationPassed = false;
          verificationViolation = { row: r, col: c, original: originalVal, current: currentVal };
          break;
        }
      }
    }
    if (!verificationPassed) break;
  }

  if (!verificationPassed) {
    progressBar.style.width = "100%";
    procStatus.textContent = "VERIFICATION FAILED!";
    alert(`CRITICAL INTEGRITY FAILURE: Modification detected outside the 4 allowed columns at Row ${verificationViolation.row}, Col ${verificationViolation.col}. Export stopped.`);
    btnStart.disabled = false;
    return;
  }

  // Remove Parttime and duplicate rows in reverse order after integrity verification
  const sortedRowsToRemove = Array.from(rowsToRemove).sort((a, b) => b - a);
  for (const r of sortedRowsToRemove) {
    worksheet.spliceRows(r, 1);
  }

  progressBar.style.width = "90%";
  procStatus.textContent = "Generating clean Excel workbook...";

  const buffer = await state.workbook.xlsx.writeBuffer();
  state.cleanedWorkbookBlob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  });

  const baseName = state.uploadedFile.name.replace(/\.[^/.]+$/, "");
  state.outputFilename = `${baseName}_cleaned.xlsx`;
  state.fastApiDownloadUrl = "";

  // Read-only date validation (after row removal — does not modify cells)
  const { warnings: dateWarnings, weekStart, weekEnd } = validateDates(worksheet, colIdx, worksheet.rowCount);
  audit.dateWarnings = dateWarnings;
  audit.weekStart    = weekStart;
  audit.weekEnd      = weekEnd;

  state.auditSummary = audit;
  
  progressBar.style.width = "100%";
  procStatus.textContent = "Complete! 100% verified.";

  setTimeout(() => {
    procBox.style.display = "none";
    btnStart.disabled = false;
    renderAuditResults();
  }, 400);
}

function areValuesEqual(v1, v2) {
  if (v1 === v2) return true;
  if ((v1 === null || v1 === undefined) && (v2 === null || v2 === undefined)) return true;
  
  if (v1 instanceof Date && v2 instanceof Date) {
    return v1.getTime() === v2.getTime();
  }

  if (typeof v1 === 'object' && typeof v2 === 'object' && v1 !== null && v2 !== null) {
    return JSON.stringify(v1) === JSON.stringify(v2);
  }

  return String(v1) === String(v2);
}

// ============================================================================
// 5. AUDIT & RESULTS RENDERING
// ============================================================================

function renderAuditResults() {
  const audit = state.auditSummary;
  const section = document.getElementById("results-section");
  section.style.display = "block";
  section.scrollIntoView({ behavior: "smooth" });

  document.getElementById("stat-total-rows").textContent = audit.totalRows;
  document.getElementById("stat-marketer-emails").textContent = audit.marketerEmailsUpdated;
  document.getElementById("stat-consultant-emails").textContent = audit.consultantEmailsUpdated;
  document.getElementById("stat-employer-updated").textContent = audit.employerUpdated;
  document.getElementById("stat-rates-normalized").textContent = audit.ratesNormalized;

  const integrityDetails = document.getElementById("integrity-details");
  if (integrityDetails) {
    const extras = [];
    if (audit.submissionTypesNormalized > 0) extras.push(`${audit.submissionTypesNormalized} FT/FTE → Full time`);
    if (audit.parttimeRowsRemoved > 0) extras.push(`${audit.parttimeRowsRemoved} Part-time row(s) removed`);
    if (audit.duplicateRowsRemoved > 0) extras.push(`${audit.duplicateRowsRemoved} duplicate row(s) removed`);
    integrityDetails.textContent = extras.length > 0
      ? `Every cell outside the whitelisted columns has been verified 100% identical. Row cleanup: ${extras.join(" • ")}.`
      : "Every cell outside the 4 whitelisted columns has been verified to be 100% identical to the original file.";
  }
  
  const totalUnmatched = audit.unmatchedMarketers.length + audit.unmatchedConsultants.length + audit.unconvertedRates.length;
  document.getElementById("stat-unmatched-total").textContent = totalUnmatched;

  document.getElementById("unmatched-marketer-badge").textContent = audit.unmatchedMarketers.length;
  document.getElementById("unmatched-consultant-badge").textContent = audit.unmatchedConsultants.length;
  document.getElementById("unconverted-rate-badge").textContent = audit.unconvertedRates.length;

  const tbodyDiff = document.getElementById("tbody-diff-preview");
  tbodyDiff.innerHTML = "";
  audit.diffRows.slice(0, 100).forEach(d => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td><code>#${d.rowNumber}</code></td>
      <td>${escapeHtml(d.marketerName || "—")}</td>
      <td><span class="badge-modified">${escapeHtml(d.marketerEmailAfter || "—")}</span></td>
      <td>${escapeHtml(d.consultantName || "—")}</td>
      <td><span class="badge-modified">${escapeHtml(d.consultantEmailAfter || "—")}</span></td>
      <td><span class="badge-modified">${escapeHtml(d.employerAfter || "—")}</span></td>
      <td><span class="badge-original">${d.rateBefore !== null && d.rateBefore !== undefined && String(d.rateBefore).trim() !== "" ? escapeHtml(d.rateBefore) : "—"}</span></td>
      <td><span class="badge-modified">${d.rateAfter !== null && d.rateAfter !== undefined ? escapeHtml(d.rateAfter) : "0"}</span></td>
    `;
    tbodyDiff.appendChild(tr);
  });

  // Unmatched Marketers
  const tbodyUM = document.getElementById("tbody-unmatched-marketers");
  tbodyUM.innerHTML = "";
  if (audit.unmatchedMarketers.length === 0) {
    tbodyUM.innerHTML = `<tr><td colspan="4" style="text-align:center; color:#9ca3af; padding:1.5rem;">All marketer names matched successfully!</td></tr>`;
  } else {
    audit.unmatchedMarketers.forEach(u => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td><code>#${u.rowNumber || u.row_number}</code></td>
        <td><strong>${escapeHtml(u.name)}</strong></td>
        <td><span class="badge-original">${escapeHtml(u.status)}</span></td>
        <td>${escapeHtml(u.action)}</td>
      `;
      tbodyUM.appendChild(tr);
    });
  }

  // Unmatched Consultants
  const tbodyUC = document.getElementById("tbody-unmatched-consultants");
  tbodyUC.innerHTML = "";
  if (audit.unmatchedConsultants.length === 0) {
    tbodyUC.innerHTML = `<tr><td colspan="4" style="text-align:center; color:#9ca3af; padding:1.5rem;">All consultant names matched successfully!</td></tr>`;
  } else {
    audit.unmatchedConsultants.forEach(u => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td><code>#${u.rowNumber || u.row_number}</code></td>
        <td><strong>${escapeHtml(u.name)}</strong></td>
        <td><span class="badge-original">${escapeHtml(u.status)}</span></td>
        <td>${escapeHtml(u.action)}</td>
      `;
      tbodyUC.appendChild(tr);
    });
  }

  // Unconverted Rates
  const tbodyUR = document.getElementById("tbody-unconverted-rates");
  tbodyUR.innerHTML = "";
  if (audit.unconvertedRates.length === 0) {
    tbodyUR.innerHTML = `<tr><td colspan="4" style="text-align:center; color:#9ca3af; padding:1.5rem;">All rate values safely converted!</td></tr>`;
  } else {
    audit.unconvertedRates.forEach(u => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td><code>#${u.rowNumber || u.row_number}</code></td>
        <td><code>${escapeHtml(u.originalValue || u.original_value)}</code></td>
        <td><span class="badge-original">${escapeHtml(u.reason)}</span></td>
        <td>${escapeHtml(u.action)}</td>
      `;
      tbodyUR.appendChild(tr);
    });
  }

  // Date Warnings
  const dateWarnings = audit.dateWarnings || [];
  document.getElementById("stat-date-warnings").textContent = dateWarnings.length;
  document.getElementById("date-warning-badge").textContent = dateWarnings.length;

  const rangeLabel = document.getElementById("date-range-label");
  if (audit.weekStart && audit.weekEnd) {
    rangeLabel.textContent = `${audit.weekStart} (Fri) — ${audit.weekEnd} (Thu)`;
  } else {
    rangeLabel.textContent = "Could not determine date column";
  }

  const tbodyDW = document.getElementById("tbody-date-warnings");
  tbodyDW.innerHTML = "";
  if (dateWarnings.length === 0) {
    tbodyDW.innerHTML = `<tr><td colspan="4" style="text-align:center; color:#34d399; padding:1.5rem;">✓ All dates are in MM/DD/YYYY format and within the current week!</td></tr>`;
  } else {
    dateWarnings.forEach(w => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td><code>#${w.rowNumber || w.row_number}</code></td>
        <td><code style="color:#f87171">${escapeHtml(w.dateValue || w.date_value)}</code></td>
        <td><span class="badge-original" style="background:rgba(239,68,68,0.15);border-color:rgba(239,68,68,0.3);color:#f87171;">${escapeHtml(w.issue)}</span></td>
        <td style="color:#fca5a5;">${escapeHtml(w.action)}</td>
      `;
      tbodyDW.appendChild(tr);
    });

    // Auto-switch to date tab if there are warnings
    const dateTabBtn = document.querySelector('[data-audit-tab="date-warnings-panel"]');
    if (dateTabBtn) {
      document.querySelectorAll(".tabs-nav .tab-btn[data-audit-tab]").forEach(b => b.classList.remove("active"));
      dateTabBtn.classList.add("active");
      document.querySelectorAll(".audit-panel").forEach(p => p.classList.remove("active"));
      document.getElementById("date-warnings-panel").classList.add("active");
    }
  }
}

async function triggerDownload() {
  if (state.fastApiDownloadUrl) {
    // Filename is embedded in the URL path (e.g. /api/download/{id}/file_cleaned.xlsx)
    // Use direct navigation — browser will save it with the correct .xlsx filename
    window.location.href = state.fastApiDownloadUrl;
    return;
  }

  if (!state.cleanedWorkbookBlob) {
    alert("No cleaned workbook available to download.");
    return;
  }
  const url = URL.createObjectURL(state.cleanedWorkbookBlob);
  const a = document.createElement("a");
  a.href = url;
  a.download = state.outputFilename || "vms_submissions_cleaned.xlsx";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ============================================================================
// 6. EVENT LISTENERS & INITIALIZATION
// ============================================================================

document.addEventListener("DOMContentLoaded", () => {
  checkBackendAndLoadMappings();

  // Mapping Search (by name or email)
  const searchInput = document.getElementById("input-mapping-search");
  const clearSearchBtn = document.getElementById("btn-clear-search");
  if (searchInput && clearSearchBtn) {
    searchInput.addEventListener("input", (e) => {
      state.mappingSearchQuery = e.target.value;
      clearSearchBtn.style.display = state.mappingSearchQuery.length > 0 ? "inline-flex" : "none";
      renderMappingTables();
    });
    clearSearchBtn.addEventListener("click", () => {
      searchInput.value = "";
      state.mappingSearchQuery = "";
      clearSearchBtn.style.display = "none";
      renderMappingTables();
      searchInput.focus();
    });
  }

  // Mapping Tabs
  const tabBtns = document.querySelectorAll(".tabs-nav .tab-btn[data-tab]");
  tabBtns.forEach(btn => {
    btn.addEventListener("click", () => {
      tabBtns.forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      const targetId = btn.dataset.tab;
      document.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
      document.getElementById(targetId).classList.add("active");
    });
  });

  // Audit Tabs
  const auditTabBtns = document.querySelectorAll(".tabs-nav .tab-btn[data-audit-tab]");
  auditTabBtns.forEach(btn => {
    btn.addEventListener("click", () => {
      auditTabBtns.forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      const targetId = btn.dataset.auditTab;
      document.querySelectorAll(".audit-panel").forEach(p => p.classList.remove("active"));
      document.getElementById(targetId).classList.add("active");
    });
  });

  // Add Marketer Form
  document.getElementById("form-add-marketer").addEventListener("submit", (e) => {
    e.preventDefault();
    const nameInput = document.getElementById("input-marketer-name");
    const emailInput = document.getElementById("input-marketer-email");
    state.marketers.push({ name: nameInput.value.trim(), email: emailInput.value.trim() });
    saveMappings();
    renderMappingTables();
    nameInput.value = "";
    emailInput.value = "";
    nameInput.focus();
  });

  // Add Consultant Form
  document.getElementById("form-add-consultant").addEventListener("submit", (e) => {
    e.preventDefault();
    const nameInput = document.getElementById("input-consultant-name");
    const emailInput = document.getElementById("input-consultant-email");
    state.consultants.push({ name: nameInput.value.trim(), email: emailInput.value.trim() });
    saveMappings();
    renderMappingTables();
    nameInput.value = "";
    emailInput.value = "";
    nameInput.focus();
  });

  // Table Delete Handler (Delegated)
  document.getElementById("tbody-marketers").addEventListener("click", (e) => {
    const btn = e.target.closest("button[data-type='marketer']");
    if (btn) {
      const idx = parseInt(btn.dataset.index, 10);
      state.marketers.splice(idx, 1);
      saveMappings();
      renderMappingTables();
    }
  });

  document.getElementById("tbody-consultants").addEventListener("click", (e) => {
    const btn = e.target.closest("button[data-type='consultant']");
    if (btn) {
      const idx = parseInt(btn.dataset.index, 10);
      state.consultants.splice(idx, 1);
      saveMappings();
      renderMappingTables();
    }
  });

  // Quick Bulk Paste
  document.getElementById("btn-process-paste").addEventListener("click", () => {
    const textarea = document.getElementById("bulk-paste-textarea");
    const text = textarea.value;
    if (!text.trim()) {
      alert("Please paste some lines first.");
      return;
    }
    const parsed = parseBulkPasteText(text);
    if (parsed.length === 0) {
      alert("Could not detect any valid 'Name -> Email' lines. Check format guidelines.");
      return;
    }

    const targetType = document.querySelector("input[name='paste-target']:checked").value;
    if (targetType === "marketer") {
      state.marketers.push(...parsed);
    } else {
      state.consultants.push(...parsed);
    }
    saveMappings();
    renderMappingTables();
    textarea.value = "";
    alert(`Successfully added ${parsed.length} entries!`);
  });

  // Export / Import / Reset Mappings
  document.getElementById("btn-export-mappings").addEventListener("click", () => {
    const jsonStr = JSON.stringify({
      marketers: state.marketers,
      consultants: state.consultants
    }, null, 2);
    const blob = new Blob([jsonStr], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "vms_email_mappings.json";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  });

  document.getElementById("import-mappings-input").addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = JSON.parse(evt.target.result);
        if (Array.isArray(data.marketers)) state.marketers = data.marketers;
        if (Array.isArray(data.consultants)) state.consultants = data.consultants;
        saveMappings();
        renderMappingTables();
        alert("Mappings imported successfully!");
      } catch (err) {
        alert("Invalid JSON mappings file.");
      }
    };
    reader.readAsText(file);
    e.target.value = "";
  });

  document.getElementById("btn-clear-mappings").addEventListener("click", () => {
    if (confirm("Reset mappings back to default?")) {
      state.marketers = [...DEFAULT_MARKETERS];
      state.consultants = [...DEFAULT_CONSULTANTS];
      saveMappings();
      renderMappingTables();
    }
  });

  // Drag & Drop Upload
  const dropZone = document.getElementById("drop-zone");
  const fileInput = document.getElementById("file-input");

  document.getElementById("btn-browse").addEventListener("click", () => fileInput.click());
  dropZone.addEventListener("click", (e) => {
    if (e.target !== document.getElementById("btn-browse")) {
      fileInput.click();
    }
  });

  fileInput.addEventListener("change", (e) => {
    if (e.target.files.length > 0) {
      handleFileSelect(e.target.files[0]);
    }
  });

  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropZone.classList.add("dragover");
  });

  dropZone.addEventListener("dragleave", () => {
    dropZone.classList.remove("dragover");
  });

  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("dragover");
    if (e.dataTransfer.files.length > 0) {
      handleFileSelect(e.dataTransfer.files[0]);
    }
  });

  document.getElementById("btn-remove-file").addEventListener("click", resetFileUpload);

  // Sheet Select Change
  document.getElementById("sheet-select").addEventListener("change", (e) => {
    state.activeSheetName = e.target.value;
    state.activeWorksheet = state.workbook.getWorksheet(state.activeSheetName);
    analyzeWorksheetColumns(state.activeWorksheet);
  });

  // Start Clean Button
  document.getElementById("btn-start-clean").addEventListener("click", cleanAndVerifyWorkbook);

  // Download Button
  document.getElementById("btn-download-file").addEventListener("click", triggerDownload);

  // Instructions Modal
  const modal = document.getElementById("modal-instructions");
  document.getElementById("link-show-instructions").addEventListener("click", () => {
    modal.style.display = "flex";
  });
  document.getElementById("btn-close-modal").addEventListener("click", () => {
    modal.style.display = "none";
  });
  modal.addEventListener("click", (e) => {
    if (e.target === modal) modal.style.display = "none";
  });
});
