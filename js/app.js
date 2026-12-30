/**
 * UI controller for M-PESA Statement to Excel web application.
 */

import { createSummary, parseAnyText } from "./parser.js";
import { PdfPasswordError, extractAndParsePdf } from "./pdf-extractor.js";
import { downloadCsv, downloadExcelWorkbook } from "./excel-exporter.js";

const SAMPLE_SMS_DATA = [
  "UB24A10001 Confirmed. You have received Ksh25,000.00 from ACME KENYA LTD 0711223344 on 1/11/25 at 9:05 AM. New M-PESA balance is Ksh28,450.00.",
  "UB24A10002 Confirmed. Ksh4,200.00 sent to KPLC PREPAID for account 14234567890 on 1/11/25 at 10:18 AM. New M-PESA balance is Ksh24,227.00. Transaction cost, Ksh23.00.",
  "UB24A10003 Confirmed. Ksh1,850.00 paid to NAIVAS SUPERMARKET WESTLANDS on 1/11/25 at 1:42 PM. New M-PESA balance is Ksh22,377.00. Transaction cost, Ksh0.00.",
  "UB24A10004 Confirmed. on 2/11/25 at 8:30 AM Withdraw Ksh3,000.00 from 234567 - JUMBO AGENCIES KILIMANI New M-PESA balance is Ksh19,322.00. Transaction cost, Ksh55.00.",
  "UB24A10005 Confirmed. Ksh5,000.00 sent to ZIIDI on 2/11/25 at 3:10 PM. New M-PESA balance is Ksh14,322.00. Transaction cost, Ksh0.00.",
  "UB24A10006 Confirmed. Ksh250.00 of airtime bought on 3/11/25 at 7:45 AM. New M-PESA balance is Ksh14,072.00. Transaction cost, Ksh0.00.",
  "UB24A10007 Confirmed. Ksh1,200.00 sent to MARY WANJIKU 0722***890 on 3/11/25 at 6:22 PM. New M-PESA balance is Ksh12,849.00. Transaction cost, Ksh23.00.",
  "UB24A10008 Confirmed. You have received Ksh2,000.00 from ZIIDI on 4/11/25 at 11:05 AM. New M-PESA balance is Ksh14,849.00.",
  "Failed. Insufficient funds in your M-PESA account to complete payment of Ksh50,000.00.",
  "You have cancelled the transaction to 400200.",
].join("\n");

const PAGE_SIZE = 50;

const state = {
  selectedFile: null,
  selectedBuffer: null,
  parsedResult: null,
  sourceLabel: "",
  filteredRows: [],
  currentPage: 1,
  expandedRowIds: new Set(),
};

// DOM References
const el = {
  intakeStage: document.getElementById("intake-stage"),
  resultsStage: document.getElementById("results-stage"),
  modeFileTab: document.getElementById("mode-file-tab"),
  modePasteTab: document.getElementById("mode-paste-tab"),
  modeFilePanel: document.getElementById("mode-file-panel"),
  modePastePanel: document.getElementById("mode-paste-panel"),

  fileInput: document.getElementById("file-input"),
  dropzone: document.getElementById("dropzone"),
  fileSelectedBar: document.getElementById("file-selected-bar"),
  selectedFileBadge: document.getElementById("selected-file-badge"),
  selectedFileName: document.getElementById("selected-file-name"),
  selectedFileSize: document.getElementById("selected-file-size"),
  changeFileBtn: document.getElementById("change-file-btn"),

  pdfForm: document.getElementById("pdf-form"),
  passwordLabelText: document.getElementById("password-label-text"),
  pdfPasswordInput: document.getElementById("pdf-password-input"),
  togglePasswordBtn: document.getElementById("toggle-password-btn"),
  eyeIconOpen: document.getElementById("eye-icon-open"),
  eyeIconClosed: document.getElementById("eye-icon-closed"),
  extractPdfBtn: document.getElementById("extract-pdf-btn"),
  extractBtnLabel: document.getElementById("extract-btn-label"),

  smsPasteInput: document.getElementById("sms-paste-input"),
  clearPasteBtn: document.getElementById("clear-paste-btn"),
  parsePasteBtn: document.getElementById("parse-paste-btn"),
  loadSampleBtn: document.getElementById("load-sample-btn"),

  progressBox: document.getElementById("progress-box"),
  progressLabel: document.getElementById("progress-label"),
  progressPct: document.getElementById("progress-pct"),
  progressFill: document.getElementById("progress-fill"),
  intakeAlert: document.getElementById("intake-alert"),

  resultsHeading: document.getElementById("results-heading"),
  resultsMetaChips: document.getElementById("results-meta-chips"),
  downloadXlsxBtn: document.getElementById("download-xlsx-btn"),
  downloadCsvBtn: document.getElementById("download-csv-btn"),
  startOverBtn: document.getElementById("start-over-btn"),

  kpiMoneyIn: document.getElementById("kpi-money-in"),
  kpiMoneyInSub: document.getElementById("kpi-money-in-sub"),
  kpiMoneyOut: document.getElementById("kpi-money-out"),
  kpiMoneyOutSub: document.getElementById("kpi-money-out-sub"),
  kpiFees: document.getElementById("kpi-fees"),
  kpiFeesSub: document.getElementById("kpi-fees-sub"),
  kpiNet: document.getElementById("kpi-net"),
  kpiNetSub: document.getElementById("kpi-net-sub"),

  countTransactions: document.getElementById("count-transactions"),
  countUnparsed: document.getElementById("count-unparsed"),
  countFailed: document.getElementById("count-failed"),

  sheetTabs: [
    { tab: document.getElementById("tab-transactions"), panel: document.getElementById("panel-transactions") },
    { tab: document.getElementById("tab-summary"), panel: document.getElementById("panel-summary") },
    { tab: document.getElementById("tab-unparsed"), panel: document.getElementById("panel-unparsed") },
    { tab: document.getElementById("tab-failed"), panel: document.getElementById("panel-failed") },
  ],

  txSearch: document.getElementById("tx-search"),
  txTypeFilter: document.getElementById("tx-type-filter"),
  txDirectionFilter: document.getElementById("tx-direction-filter"),
  txFilterCount: document.getElementById("tx-filter-count"),
  txTableBody: document.getElementById("tx-table-body"),
  txEmptyState: document.getElementById("tx-empty-state"),
  txEmptyHint: document.getElementById("tx-empty-hint"),
  txPagination: document.getElementById("tx-pagination"),
  txPageInfo: document.getElementById("tx-page-info"),
  txPrevPage: document.getElementById("tx-prev-page"),
  txNextPage: document.getElementById("tx-next-page"),

  rawPdfDiagnostic: document.getElementById("raw-pdf-diagnostic"),
  rawPdfPreview: document.getElementById("raw-pdf-preview"),

  summaryOverallBody: document.getElementById("summary-overall-body"),
  summaryChartBars: document.getElementById("summary-chart-bars"),
  summaryTypeBody: document.getElementById("summary-type-body"),
  summaryDailyBody: document.getElementById("summary-daily-body"),

  unparsedTableBody: document.getElementById("unparsed-table-body"),
  unparsedEmpty: document.getElementById("unparsed-empty"),
  failedTableBody: document.getElementById("failed-table-body"),
  failedEmpty: document.getElementById("failed-empty"),
};

// =========================================================================
// Formatting helpers
// =========================================================================

function formatKsh(val, showSign = false) {
  if (val == null || Number.isNaN(val)) return "—";
  const abs = Math.abs(val).toLocaleString("en-KE", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
  if (val < 0) return `-Ksh ${abs}`;
  if (showSign && val > 0) return `+Ksh ${abs}`;
  return `Ksh ${abs}`;
}

function formatDate(d) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return "—";
  const dd = String(d.getDate()).padStart(2, "0");
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function formatTime(d) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return "";
  let h = d.getHours();
  const ampm = h >= 12 ? "PM" : "AM";
  h = h % 12 || 12;
  return `${String(h).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")} ${ampm}`;
}

function formatDateTime(d) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return "—";
  return `${formatDate(d)} ${formatTime(d)}`;
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function escapeHtml(text) {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

// =========================================================================
// Alerts & Progress
// =========================================================================

function showAlert(kind, message) {
  el.intakeAlert.className = `alert alert-${kind}`;
  const icon =
    kind === "error"
      ? `<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/></svg>`
      : `<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/></svg>`;
  el.intakeAlert.innerHTML = `${icon}<span>${escapeHtml(message)}</span>`;
  el.intakeAlert.classList.remove("hidden");
}

function hideAlert() {
  el.intakeAlert.classList.add("hidden");
  el.intakeAlert.innerHTML = "";
}

function setProgress(visible, label = "", pct = 0) {
  if (!visible) {
    el.progressBox.classList.add("hidden");
    return;
  }
  el.progressBox.classList.remove("hidden");
  el.progressLabel.textContent = label;
  const clamped = Math.max(0, Math.min(100, Math.round(pct)));
  el.progressPct.textContent = `${clamped}%`;
  el.progressFill.style.width = `${clamped}%`;
}

// =========================================================================
// Mode Switching (File Upload vs Paste SMS)
// =========================================================================

function switchInputMode(mode) {
  hideAlert();
  const isFile = mode === "file";
  el.modeFileTab.setAttribute("aria-selected", String(isFile));
  el.modePasteTab.setAttribute("aria-selected", String(!isFile));
  el.modeFilePanel.classList.toggle("hidden", !isFile);
  el.modePastePanel.classList.toggle("hidden", isFile);
}

el.modeFileTab.addEventListener("click", () => switchInputMode("file"));
el.modePasteTab.addEventListener("click", () => switchInputMode("paste"));

// =========================================================================
// File Selection & PDF Unlock Flow
// =========================================================================

function resetPasswordPromptState() {
  el.pdfForm.classList.remove("needs-password");
  el.passwordLabelText.textContent = "PDF Password (optional if unlocked)";
  el.extractBtnLabel.textContent = "Extract Transactions";
}

function setPasswordPromptRequired(isIncorrect = false) {
  el.pdfForm.classList.add("needs-password");
  el.passwordLabelText.textContent = isIncorrect
    ? "Incorrect PDF Password — try again"
    : "Password Required to Unlock PDF";
  el.extractBtnLabel.textContent = "Unlock & Extract";
  el.pdfPasswordInput.focus();
  el.pdfPasswordInput.select();
}

function resetFileSelection() {
  state.selectedFile = null;
  state.selectedBuffer = null;
  el.fileInput.value = "";
  el.dropzone.classList.remove("hidden");
  el.fileSelectedBar.classList.add("hidden");
  el.pdfForm.classList.remove("hidden");
  el.extractPdfBtn.disabled = true;
  el.pdfPasswordInput.value = "";
  resetPasswordPromptState();
  hideAlert();
  setProgress(false);
}

async function handleSelectedFile(file) {
  if (!file) return;
  hideAlert();
  resetPasswordPromptState();

  const isPdf =
    file.type === "application/pdf" || file.name.toLowerCase().endsWith(".pdf");
  const isTxt =
    file.type === "text/plain" || file.name.toLowerCase().endsWith(".txt");

  if (!isPdf && !isTxt) {
    showAlert("error", "Please select a .pdf M-PESA statement or a .txt SMS export file.");
    return;
  }

  state.selectedFile = file;
  el.selectedFileBadge.textContent = isPdf ? "PDF" : "TXT";
  el.selectedFileName.textContent = file.name;
  el.selectedFileSize.textContent = formatBytes(file.size);
  el.dropzone.classList.add("hidden");
  el.fileSelectedBar.classList.remove("hidden");
  el.extractPdfBtn.disabled = false;

  if (isTxt) {
    el.pdfForm.classList.add("hidden");
    try {
      const text = await file.text();
      const parsed = parseAnyText(text);
      showResults(parsed, file.name);
    } catch (err) {
      showAlert("error", err.message || "Could not read text file.");
    }
    return;
  }

  // PDF file: read into memory immediately and try unlocking with whatever password is in the input
  el.pdfForm.classList.remove("hidden");
  state.selectedBuffer = await file.arrayBuffer();
  await attemptPdfExtraction();
}

async function attemptPdfExtraction() {
  if (!state.selectedFile || !state.selectedBuffer) return;

  hideAlert();
  el.extractPdfBtn.disabled = true;
  const password = el.pdfPasswordInput.value;
  setProgress(true, password ? "Unlocking PDF…" : "Opening PDF…", 10);

  try {
    const result = await extractAndParsePdf(
      state.selectedBuffer,
      password,
      ({ page, totalPages }) => {
        const pct = 15 + (page / Math.max(totalPages, 1)) * 80;
        setProgress(true, `Reading page ${page} of ${totalPages}…`, pct);
      }
    );
    setProgress(true, "Finalising cash-flow summary…", 100);
    setTimeout(() => {
      setProgress(false);
      showResults(result, state.selectedFile.name);
    }, 120);
  } catch (err) {
    setProgress(false);
    el.extractPdfBtn.disabled = false;

    if (err instanceof PdfPasswordError) {
      if (err.code === "PASSWORD_REQUIRED") {
        setPasswordPromptRequired(false);
        showAlert("warn", err.message);
      } else {
        setPasswordPromptRequired(true);
        showAlert("error", err.message);
      }
      return;
    }

    showAlert("error", err.message || "Failed to parse this PDF file.");
  }
}

// Dropzone interactions
el.dropzone.addEventListener("click", () => el.fileInput.click());
el.dropzone.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    el.fileInput.click();
  }
});

["dragenter", "dragover"].forEach((evt) => {
  el.dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    el.dropzone.classList.add("is-dragover");
  });
});
["dragleave", "drop"].forEach((evt) => {
  el.dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    el.dropzone.classList.remove("is-dragover");
  });
});
el.dropzone.addEventListener("drop", (e) => {
  const file = e.dataTransfer?.files?.[0];
  if (file) handleSelectedFile(file);
});

el.fileInput.addEventListener("change", (e) => {
  const file = e.target.files?.[0];
  if (file) handleSelectedFile(file);
});

el.changeFileBtn.addEventListener("click", resetFileSelection);

el.pdfForm.addEventListener("submit", (e) => {
  e.preventDefault();
  if (state.selectedFile) {
    attemptPdfExtraction();
  }
});

el.togglePasswordBtn.addEventListener("click", () => {
  const isHidden = el.pdfPasswordInput.type === "password";
  el.pdfPasswordInput.type = isHidden ? "text" : "password";
  el.eyeIconOpen.classList.toggle("hidden", isHidden);
  el.eyeIconClosed.classList.toggle("hidden", !isHidden);
  el.togglePasswordBtn.setAttribute("aria-label", isHidden ? "Hide password" : "Show password");
  el.togglePasswordBtn.title = isHidden ? "Hide password" : "Show password";
});

// Paste SMS handlers
el.clearPasteBtn.addEventListener("click", () => {
  el.smsPasteInput.value = "";
  hideAlert();
  el.smsPasteInput.focus();
});

el.parsePasteBtn.addEventListener("click", () => {
  hideAlert();
  const text = el.smsPasteInput.value.trim();
  if (!text) {
    showAlert("warn", "Paste one or more M-PESA SMS messages first.");
    return;
  }
  const parsed = parseAnyText(text);
  showResults(parsed, "Pasted M-PESA SMS Export");
});

el.loadSampleBtn.addEventListener("click", () => {
  const parsed = parseAnyText(SAMPLE_SMS_DATA);
  showResults(parsed, "Sample M-PESA Activity");
});

// =========================================================================
// Results Rendering
// =========================================================================

function showResults(parsedResult, sourceLabel) {
  state.parsedResult = parsedResult;
  state.sourceLabel = sourceLabel;
  state.currentPage = 1;
  state.expandedRowIds.clear();

  el.intakeStage.classList.add("hidden");
  el.resultsStage.classList.remove("hidden");

  renderHeaderAndKpis(parsedResult, sourceLabel);
  populateTypeFilter(parsedResult.activity);
  el.txSearch.value = "";
  el.txTypeFilter.value = "";
  el.txDirectionFilter.value = "";
  applyTransactionFilters();
  renderSummaryTab(parsedResult);
  renderUnparsedTab(parsedResult.unparsed);
  renderFailedTab(parsedResult.nonCompleted);

  // Diagnostic raw text panel (automatically expanded if 0 records extracted from a PDF)
  if (parsedResult.rawTextSample) {
    el.rawPdfDiagnostic.classList.remove("hidden");
    el.rawPdfPreview.textContent = parsedResult.rawTextSample;
    el.rawPdfDiagnostic.open = parsedResult.activity.length === 0;
  } else {
    el.rawPdfDiagnostic.classList.add("hidden");
  }

  selectSheetTab(0);
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function renderHeaderAndKpis(parsedResult, sourceLabel) {
  const { activity, unparsed, nonCompleted, metadata, sourceFormat, pageCount } = parsedResult;
  const { overall } = createSummary(activity);

  const metricMap = new Map(overall.map((item) => [item.Metric, item.Value]));
  const totalIn = metricMap.get("Total money into M-PESA") || 0;
  const totalOut = metricMap.get("Total money out (before fees)") || 0;
  const totalFees = metricMap.get("Transaction charges") || 0;
  const totalDebit = metricMap.get("Total deducted from M-PESA") || 0;
  const netMove = metricMap.get("Net M-PESA movement") || 0;
  const openingBal = metricMap.get("Estimated opening balance");
  const closingBal = metricMap.get("Latest recorded balance");
  const reconDiff = metricMap.get("Balance reconciliation difference");

  const inCount = activity.filter((r) => r.Direction === "In").length;
  const outCount = activity.filter((r) => r.Direction === "Out").length;

  el.resultsHeading.textContent = metadata?.customerName
    ? `${metadata.customerName} — M-PESA Statement`
    : sourceLabel;

  const chips = [];
  const formatLabel =
    sourceFormat === "pdf_statement" ? "Safaricom PDF Statement" : "M-PESA SMS Export";
  chips.push(`<span class="chip">${escapeHtml(formatLabel)}</span>`);
  if (pageCount) {
    chips.push(`<span class="chip">${pageCount} ${pageCount === 1 ? "page" : "pages"}</span>`);
  }
  if (metadata?.mobileNumber) {
    chips.push(`<span class="chip mono">${escapeHtml(metadata.mobileNumber)}</span>`);
  }
  if (metadata?.statementPeriod) {
    chips.push(`<span class="chip">${escapeHtml(metadata.statementPeriod)}</span>`);
  }
  if (reconDiff != null) {
    if (Math.abs(reconDiff) < 0.005) {
      chips.push(`<span class="chip chip-ok">Balance reconciled (Ksh 0.00 diff)</span>`);
    } else {
      chips.push(
        `<span class="chip chip-warn">Reconciliation diff: ${escapeHtml(formatKsh(reconDiff, true))}</span>`
      );
    }
  }
  el.resultsMetaChips.innerHTML = chips.join("");

  // KPIs
  el.kpiMoneyIn.textContent = formatKsh(totalIn);
  el.kpiMoneyInSub.textContent = `${inCount} incoming ${inCount === 1 ? "transaction" : "transactions"}`;

  el.kpiMoneyOut.textContent = formatKsh(totalOut);
  el.kpiMoneyOutSub.textContent = `${outCount} outgoing ${outCount === 1 ? "transaction" : "transactions"}`;

  el.kpiFees.textContent = formatKsh(totalFees);
  el.kpiFeesSub.textContent = `Total debit: ${formatKsh(totalDebit)}`;

  el.kpiNet.textContent = formatKsh(netMove, true);
  el.kpiNet.className = `kpi-value ${netMove > 0 ? "is-in" : netMove < 0 ? "is-out" : ""}`;
  if (openingBal != null && closingBal != null) {
    el.kpiNetSub.textContent = `${formatKsh(openingBal)} → ${formatKsh(closingBal)}`;
  } else if (closingBal != null) {
    el.kpiNetSub.textContent = `Latest balance: ${formatKsh(closingBal)}`;
  } else {
    el.kpiNetSub.textContent = `${activity.length} confirmed records`;
  }

  // Tab counts
  el.countTransactions.textContent = String(activity.length);
  el.countUnparsed.textContent = String(unparsed.length);
  el.countFailed.textContent = String(nonCompleted.length);
}

function populateTypeFilter(activity) {
  const types = Array.from(new Set(activity.map((r) => r["Transaction Type"]))).sort();
  el.txTypeFilter.innerHTML =
    `<option value="">All transaction types</option>` +
    types.map((t) => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`).join("");
}

function applyTransactionFilters() {
  if (!state.parsedResult) return;
  const query = el.txSearch.value.trim().toLowerCase();
  const typeVal = el.txTypeFilter.value;
  const dirVal = el.txDirectionFilter.value;

  state.filteredRows = state.parsedResult.activity.filter((row) => {
    if (typeVal && row["Transaction Type"] !== typeVal) return false;
    if (dirVal && row.Direction !== dirVal) return false;
    if (query) {
      const hay = [
        row.Number,
        row.Payee,
        row["Phone / Agent Number"],
        row.Reference,
        row["Transaction Type"],
        row.Memo,
        row["Raw Message"],
      ]
        .join(" ")
        .toLowerCase();
      if (!hay.includes(query)) return false;
    }
    return true;
  });

  state.currentPage = 1;
  renderTransactionsPage();
}

function renderTransactionsPage() {
  const total = state.filteredRows.length;
  const allCount = state.parsedResult ? state.parsedResult.activity.length : 0;
  el.txFilterCount.textContent =
    total === allCount
      ? `${total} ${total === 1 ? "transaction" : "transactions"}`
      : `Showing ${total} of ${allCount}`;

  if (total === 0) {
    el.txTableBody.innerHTML = "";
    el.txEmptyState.classList.remove("hidden");
    el.txPagination.classList.add("hidden");
    el.txEmptyHint.textContent =
      allCount === 0
        ? "No recognised M-PESA transactions were found in this document. Check the extracted text below or verify that the PDF is not a scanned image."
        : "No transactions match your current search or filter.";
    return;
  }

  el.txEmptyState.classList.add("hidden");

  const totalPages = Math.max(1, Math.ceil(total / PAGE_SIZE));
  if (state.currentPage > totalPages) state.currentPage = totalPages;
  const startIdx = (state.currentPage - 1) * PAGE_SIZE;
  const pageRows = state.filteredRows.slice(startIdx, startIdx + PAGE_SIZE);

  const html = [];
  pageRows.forEach((row, idx) => {
    const rowKey = `${row.Number}-${row._SourceOrder}-${idx}`;
    const isExpanded = state.expandedRowIds.has(rowKey);
    const pillClass =
      row["Internal Transfer"] === "Yes"
        ? "type-pill is-internal"
        : row.Direction === "In"
          ? "type-pill is-in"
          : "type-pill";
    const netClass =
      row["Net M-PESA Change"] > 0
        ? "val-in"
        : row["Net M-PESA Change"] < 0
          ? "val-out"
          : "";

    html.push(`
      <tr class="clickable-row" data-row-key="${escapeHtml(rowKey)}" title="Click to toggle raw message">
        <td class="mono" style="white-space: nowrap">
          <div>${escapeHtml(formatDate(row._Timestamp))}</div>
          <div style="font-size: 11.5px; color: var(--text-muted)">${escapeHtml(formatTime(row._Timestamp))}</div>
        </td>
        <td class="mono">${escapeHtml(row.Number)}</td>
        <td class="payee-cell">
          <div class="payee-main" title="${escapeHtml(row.Payee)}">${escapeHtml(row.Payee)}</div>
          ${row["Phone / Agent Number"] ? `<div class="payee-sub">${escapeHtml(row["Phone / Agent Number"])}</div>` : ""}
        </td>
        <td><span class="${pillClass}">${escapeHtml(row["Transaction Type"])}</span></td>
        <td class="mono" style="font-size: 12.5px">${escapeHtml(row.Reference || "—")}</td>
        <td class="num-col ${row["Money In"] > 0 ? "val-in" : ""}">${row["Money In"] > 0 ? escapeHtml(formatKsh(row["Money In"])) : "—"}</td>
        <td class="num-col">${row["Money Out"] > 0 ? escapeHtml(formatKsh(row["Money Out"])) : "—"}</td>
        <td class="num-col">${row["Transaction Cost"] > 0 ? escapeHtml(formatKsh(row["Transaction Cost"])) : "—"}</td>
        <td class="num-col ${netClass}">${escapeHtml(formatKsh(row["Net M-PESA Change"], true))}</td>
        <td class="num-col">${row["Balance After"] != null ? escapeHtml(formatKsh(row["Balance After"])) : "—"}</td>
      </tr>
    `);

    if (isExpanded) {
      html.push(`
        <tr class="raw-detail-row">
          <td colspan="10"><strong>Raw Record:</strong> ${escapeHtml(row["Raw Message"])}</td>
        </tr>
      `);
    }
  });

  el.txTableBody.innerHTML = html.join("");

  if (totalPages > 1) {
    el.txPagination.classList.remove("hidden");
    el.txPageInfo.textContent = `Page ${state.currentPage} of ${totalPages} (${startIdx + 1}–${Math.min(startIdx + PAGE_SIZE, total)} of ${total})`;
    el.txPrevPage.disabled = state.currentPage <= 1;
    el.txNextPage.disabled = state.currentPage >= totalPages;
  } else {
    el.txPagination.classList.add("hidden");
  }
}

el.txTableBody.addEventListener("click", (e) => {
  const tr = e.target.closest("tr.clickable-row");
  if (!tr) return;
  const key = tr.dataset.rowKey;
  if (state.expandedRowIds.has(key)) {
    state.expandedRowIds.delete(key);
  } else {
    state.expandedRowIds.add(key);
  }
  renderTransactionsPage();
});

el.txSearch.addEventListener("input", applyTransactionFilters);
el.txTypeFilter.addEventListener("change", applyTransactionFilters);
el.txDirectionFilter.addEventListener("change", applyTransactionFilters);
el.txPrevPage.addEventListener("click", () => {
  if (state.currentPage > 1) {
    state.currentPage -= 1;
    renderTransactionsPage();
  }
});
el.txNextPage.addEventListener("click", () => {
  const totalPages = Math.ceil(state.filteredRows.length / PAGE_SIZE);
  if (state.currentPage < totalPages) {
    state.currentPage += 1;
    renderTransactionsPage();
  }
});

function renderSummaryTab(parsedResult) {
  const { overall, byType, daily } = createSummary(parsedResult.activity);

  // Overall table
  el.summaryOverallBody.innerHTML = overall
    .map((item) => {
      let formatted = "—";
      if (item.type === "datetime") formatted = formatDateTime(item.Value);
      else if (item.type === "integer") formatted = Number(item.Value).toLocaleString("en-KE");
      else if (item.Value != null) formatted = formatKsh(item.Value);
      return `
        <tr>
          <td>${escapeHtml(item.Metric)}</td>
          <td class="num-col">${escapeHtml(formatted)}</td>
        </tr>
      `;
    })
    .join("");

  // Bar visualization
  if (byType.length === 0) {
    el.summaryChartBars.innerHTML = `<div class="empty-state" style="padding: 20px"><p>No completed money movements to chart.</p></div>`;
  } else {
    const maxVal = Math.max(
      1,
      ...byType.map((r) => Math.max(r["Money In"] || 0, r["Money Out"] || 0))
    );
    el.summaryChartBars.innerHTML =
      `
      <div class="chart-legend">
        <span><span class="legend-dot" style="background: #138a4b"></span>Money In</span>
        <span><span class="legend-dot" style="background: #e06d2b"></span>Money Out</span>
      </div>
      ` +
      byType
        .map((r) => {
          const inPct = ((r["Money In"] || 0) / maxVal) * 100;
          const outPct = ((r["Money Out"] || 0) / maxVal) * 100;
          return `
            <div>
              <div class="chart-row-head">
                <span>${escapeHtml(r["Transaction Type"])} <span style="color: var(--text-muted); font-weight: 500">(${r.Count})</span></span>
                <span class="chart-row-vals">
                  ${r["Money In"] > 0 ? `In ${escapeHtml(formatKsh(r["Money In"]))}` : ""}
                  ${r["Money In"] > 0 && r["Money Out"] > 0 ? " · " : ""}
                  ${r["Money Out"] > 0 ? `Out ${escapeHtml(formatKsh(r["Money Out"]))}` : ""}
                </span>
              </div>
              ${
                inPct > 0
                  ? `<div class="bar-track"><div class="bar-fill-in" style="width: ${Math.max(2, inPct).toFixed(1)}%"></div></div>`
                  : ""
              }
              ${
                outPct > 0
                  ? `<div class="bar-track"><div class="bar-fill-out" style="width: ${Math.max(2, outPct).toFixed(1)}%"></div></div>`
                  : ""
              }
            </div>
          `;
        })
        .join("");
  }

  // Breakdown by type table
  el.summaryTypeBody.innerHTML =
    byType.length === 0
      ? `<tr><td colspan="8" style="text-align: center; color: var(--text-muted)">No completed money movements</td></tr>`
      : byType
          .map(
            (r) => `
            <tr>
              <td style="font-weight: 600">${escapeHtml(r["Transaction Type"])}</td>
              <td class="num-col">${r.Count.toLocaleString("en-KE")}</td>
              <td class="num-col">${escapeHtml(formatKsh(r.Amount))}</td>
              <td class="num-col">${escapeHtml(formatKsh(r.Fees))}</td>
              <td class="num-col ${r["Money In"] > 0 ? "val-in" : ""}">${escapeHtml(formatKsh(r["Money In"]))}</td>
              <td class="num-col">${escapeHtml(formatKsh(r["Money Out"]))}</td>
              <td class="num-col">${escapeHtml(formatKsh(r["Total Debit"]))}</td>
              <td class="num-col ${r["Net Change"] > 0 ? "val-in" : r["Net Change"] < 0 ? "val-out" : ""}">${escapeHtml(formatKsh(r["Net Change"], true))}</td>
            </tr>
          `
          )
          .join("");

  // Daily cash flow table
  el.summaryDailyBody.innerHTML =
    daily.length === 0
      ? `<tr><td colspan="5" style="text-align: center; color: var(--text-muted)">No daily cash-flow data</td></tr>`
      : daily
          .map(
            (r) => `
            <tr>
              <td class="mono">${escapeHtml(formatDate(r.Date))}</td>
              <td class="num-col ${r["Money In"] > 0 ? "val-in" : ""}">${escapeHtml(formatKsh(r["Money In"]))}</td>
              <td class="num-col">${escapeHtml(formatKsh(r["Money Out"]))}</td>
              <td class="num-col">${escapeHtml(formatKsh(r.Fees))}</td>
              <td class="num-col ${r["Net Change"] > 0 ? "val-in" : r["Net Change"] < 0 ? "val-out" : ""}">${escapeHtml(formatKsh(r["Net Change"], true))}</td>
            </tr>
          `
          )
          .join("");
}

function renderUnparsedTab(unparsed) {
  if (unparsed.length === 0) {
    el.unparsedTableBody.innerHTML = "";
    el.unparsedEmpty.classList.remove("hidden");
    return;
  }
  el.unparsedEmpty.classList.add("hidden");
  el.unparsedTableBody.innerHTML = unparsed
    .map(
      (r) => `
      <tr>
        <td class="mono">${escapeHtml(r.Number)}</td>
        <td>${escapeHtml(r.Reason)}</td>
        <td class="mono" style="font-size: 12px">${escapeHtml(r["Raw Message"])}</td>
      </tr>
    `
    )
    .join("");
}

function renderFailedTab(nonCompleted) {
  if (nonCompleted.length === 0) {
    el.failedTableBody.innerHTML = "";
    el.failedEmpty.classList.remove("hidden");
    return;
  }
  el.failedEmpty.classList.add("hidden");
  el.failedTableBody.innerHTML = nonCompleted
    .map(
      (r) => `
      <tr>
        <td><span class="type-pill">${escapeHtml(r.Status)}</span></td>
        <td class="mono" style="font-size: 12px">${escapeHtml(r["Raw Message"])}</td>
      </tr>
    `
    )
    .join("");
}

// Sheet Tab Switching
function selectSheetTab(activeIdx) {
  el.sheetTabs.forEach(({ tab, panel }, idx) => {
    const selected = idx === activeIdx;
    tab.setAttribute("aria-selected", String(selected));
    panel.classList.toggle("hidden", !selected);
  });
}

el.sheetTabs.forEach(({ tab }, idx) => {
  tab.addEventListener("click", () => selectSheetTab(idx));
});

// Export & Start Over Buttons
el.downloadXlsxBtn.addEventListener("click", async () => {
  if (!state.parsedResult) return;
  const origHtml = el.downloadXlsxBtn.innerHTML;
  el.downloadXlsxBtn.disabled = true;
  el.downloadXlsxBtn.textContent = "Generating .xlsx…";
  try {
    await downloadExcelWorkbook(state.parsedResult);
  } catch (err) {
    alert(err.message || "Failed to generate Excel workbook.");
  } finally {
    el.downloadXlsxBtn.disabled = false;
    el.downloadXlsxBtn.innerHTML = origHtml;
  }
});

el.downloadCsvBtn.addEventListener("click", () => {
  if (!state.parsedResult) return;
  downloadCsv(state.parsedResult);
});

el.startOverBtn.addEventListener("click", () => {
  state.parsedResult = null;
  el.resultsStage.classList.add("hidden");
  el.intakeStage.classList.remove("hidden");
  resetFileSelection();
  window.scrollTo({ top: 0, behavior: "smooth" });
});
