/**
 * Multi-sheet formatted Excel (.xlsx) cash-flow workbook generator.
 *
 * Mirrors write_excel() from mpesa_parser.py using vendored ExcelJS:
 *  - Transactions (21 columns, frozen header, hidden Raw Message, Ksh currency, date/time, conditional formatting)
 *  - Summary (Overall position, Breakdown by transaction type, Daily cash flow, embedded Money In vs Out chart)
 *  - Unparsed Confirmed
 *  - Failed or Cancelled
 */

import { VISIBLE_COLUMNS, buildOutputFilename, createSummary } from "./parser.js";

const CURRENCY_FMT = '"Ksh "#,##0.00;[Red]-"Ksh "#,##0.00';
const DATE_FMT = "dd/mm/yyyy";
const DATETIME_FMT = "dd/mm/yyyy hh:mm AM/PM";
const TIME_FMT = "hh:mm AM/PM";
const INT_FMT = "#,##0";

/**
 * Convert a local wall-clock Date into a UTC Date with the same Y/M/D H:M:S
 * because ExcelJS writes JS Date objects using UTC fields.
 */
function toExcelDate(d) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return null;
  return new Date(
    Date.UTC(
      d.getFullYear(),
      d.getMonth(),
      d.getDate(),
      d.getHours(),
      d.getMinutes(),
      d.getSeconds()
    )
  );
}

/**
 * Convert a local wall-clock Date into an Excel date-only value (midnight UTC).
 */
function toExcelDateOnly(d) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return null;
  return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), 0, 0, 0));
}

/**
 * Render a crisp high-DPI column chart ("Money In vs Money Out by Type") onto an
 * offscreen HTML5 Canvas so it can be embedded into the Excel Summary sheet at J4.
 * Returns a base64 PNG string or null if Canvas is unavailable (e.g. Node.js tests).
 */
function renderSummaryChartPng(byType) {
  if (typeof document === "undefined" || !byType || byType.length === 0) {
    return null;
  }

  const dpr = 2;
  const width = 640;
  const height = 360;
  const canvas = document.createElement("canvas");
  canvas.width = width * dpr;
  canvas.height = height * dpr;
  const ctx = canvas.getContext("2d");
  if (!ctx) return null;

  ctx.scale(dpr, dpr);

  // Clean white card background + subtle border
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, width, height);
  ctx.strokeStyle = "#D9E2EC";
  ctx.lineWidth = 1;
  ctx.strokeRect(0.5, 0.5, width - 1, height - 1);

  // Title
  ctx.fillStyle = "#1F4E78";
  ctx.font = "bold 15px -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
  ctx.textAlign = "center";
  ctx.fillText("Money In vs Money Out by Type", width / 2, 28);

  const padLeft = 82;
  const padRight = 24;
  const padTop = 50;
  const padBottom = 86;
  const plotW = width - padLeft - padRight;
  const plotH = height - padTop - padBottom;

  const maxVal = Math.max(
    1,
    ...byType.map((r) => Math.max(r["Money In"] || 0, r["Money Out"] || 0))
  );
  // Nice rounded upper tick
  const magnitude = Math.pow(10, Math.floor(Math.log10(maxVal)));
  const niceMax = Math.ceil(maxVal / magnitude) * magnitude;

  // Horizontal grid lines & Y axis labels
  const steps = 5;
  ctx.font = "11px -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
  ctx.textAlign = "right";
  ctx.textBaseline = "middle";
  for (let i = 0; i <= steps; i++) {
    const val = (niceMax / steps) * i;
    const y = padTop + plotH - (i / steps) * plotH;
    ctx.strokeStyle = i === 0 ? "#8FA3B8" : "#E8EEF5";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(padLeft, y);
    ctx.lineTo(padLeft + plotW, y);
    ctx.stroke();

    ctx.fillStyle = "#4A5568";
    ctx.fillText(Math.round(val).toLocaleString("en-KE"), padLeft - 8, y);
  }

  // Y-axis caption
  ctx.save();
  ctx.translate(18, padTop + plotH / 2);
  ctx.rotate(-Math.PI / 2);
  ctx.textAlign = "center";
  ctx.fillStyle = "#4A5568";
  ctx.font = "11px -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
  ctx.fillText("Kenya shillings", 0, 0);
  ctx.restore();

  // Bars
  const groupW = plotW / byType.length;
  const barW = Math.min(24, Math.max(8, groupW * 0.3));
  const gap = Math.max(3, barW * 0.2);

  byType.forEach((row, idx) => {
    const center = padLeft + groupW * idx + groupW / 2;
    const inH = ((row["Money In"] || 0) / niceMax) * plotH;
    const outH = ((row["Money Out"] || 0) / niceMax) * plotH;

    // Money In (#70AD47 matching Python chart)
    if (inH > 0) {
      ctx.fillStyle = "#70AD47";
      ctx.fillRect(center - barW - gap / 2, padTop + plotH - inH, barW, inH);
    }

    // Money Out (#ED7D31 matching Python chart)
    if (outH > 0) {
      ctx.fillStyle = "#ED7D31";
      ctx.fillRect(center + gap / 2, padTop + plotH - outH, barW, outH);
    }

    // X-axis label (rotated slightly if many categories)
    ctx.save();
    ctx.translate(center, padTop + plotH + 10);
    if (byType.length > 4) {
      ctx.rotate(-Math.PI / 6);
      ctx.textAlign = "right";
    } else {
      ctx.textAlign = "center";
    }
    ctx.textBaseline = "top";
    ctx.fillStyle = "#2D3748";
    ctx.font = "10.5px -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
    const label = row["Transaction Type"];
    ctx.fillText(label.length > 20 ? label.slice(0, 19) + "…" : label, 0, 0);
    ctx.restore();
  });

  // Legend at bottom
  const legendY = height - 18;
  ctx.textBaseline = "middle";
  ctx.textAlign = "left";
  ctx.font = "11px -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";

  ctx.fillStyle = "#70AD47";
  ctx.fillRect(width / 2 - 96, legendY - 5, 12, 10);
  ctx.fillStyle = "#2D3748";
  ctx.fillText("Money In", width / 2 - 80, legendY);

  ctx.fillStyle = "#ED7D31";
  ctx.fillRect(width / 2 + 8, legendY - 5, 12, 10);
  ctx.fillStyle = "#2D3748";
  ctx.fillText("Money Out", width / 2 + 24, legendY);

  return canvas.toDataURL("image/png");
}

function addStyledHeaderRow(sheet, startRow, startCol, headers) {
  headers.forEach((h, i) => {
    const cell = sheet.getCell(startRow, startCol + i);
    cell.value = h;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF1F4E78" },
    };
    cell.alignment = { vertical: "middle", horizontal: "left" };
  });
}

function colLetter(colIdx1Based) {
  let n = colIdx1Based;
  let str = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    str = String.fromCharCode(65 + rem) + str;
    n = Math.floor((n - 1) / 26);
  }
  return str;
}

/**
 * Add an Excel Table if rows are non-empty; otherwise write just the styled header row.
 */
function writeTableOrHeader(sheet, { name, startRow, startCol, theme, headers, rows }) {
  if (!rows || rows.length === 0) {
    addStyledHeaderRow(sheet, startRow, startCol, headers);
    return;
  }
  sheet.addTable({
    name,
    ref: `${colLetter(startCol)}${startRow}`,
    headerRow: true,
    totalsRow: false,
    style: {
      theme,
      showRowStripes: true,
    },
    columns: headers.map((header) => ({ name: header, filterButton: true })),
    rows,
  });
}

/**
 * Build the ExcelJS Workbook object in memory.
 * Accepts optional ExcelJS constructor (defaults to globalThis.ExcelJS in browser).
 */
export async function buildWorkbook(parsedResult, ExcelJSModule = null) {
  const ExcelJS = ExcelJSModule || globalThis.ExcelJS;
  if (!ExcelJS) {
    throw new Error("ExcelJS library failed to load.");
  }

  const { activity, unparsed, nonCompleted } = parsedResult;
  const { overall, byType, daily } = createSummary(activity);

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "M-PESA Receipts Exporter";
  workbook.created = new Date();

  // =========================================================================
  // Sheet 1: Transactions
  // =========================================================================
  const txSheet = workbook.addWorksheet("Transactions", {
    views: [{ state: "frozen", ySplit: 1, zoomScale: 90 }],
    properties: { defaultRowHeight: 18 },
  });

  const txRows = activity.map((row) =>
    VISIBLE_COLUMNS.map((col) => {
      if (col === "Date Paid") return toExcelDateOnly(row._Timestamp);
      if (col === "Time") return toExcelDate(row._Timestamp);
      return row[col] === undefined ? "" : row[col];
    })
  );

  writeTableOrHeader(txSheet, {
    name: "MpesaTransactions",
    startRow: 1,
    startCol: 1,
    theme: "TableStyleMedium2",
    headers: VISIBLE_COLUMNS,
    rows: txRows,
  });

  const txWidths = [
    18, 13, 14, 28, 18, 14, 31, 15, 12, 23, 12, 22, 21,
    18, 18, 18, 18, 18, 18, 17, 85,
  ];
  txWidths.forEach((width, idx) => {
    const col = txSheet.getColumn(idx + 1);
    col.width = width;
    if (idx === 1) col.numFmt = DATE_FMT; // Date Paid (B)
    if (idx === 8) col.numFmt = TIME_FMT; // Time (I)
    if (idx === 5 || (idx >= 13 && idx <= 18)) col.numFmt = CURRENCY_FMT; // F, N..S
    if (idx === 20) col.hidden = true; // U: Raw Message hidden by default
  });

  // Explicitly stamp numFmt on populated data cells so Excel/LibreOffice/Sheets honor them
  for (let r = 2; r <= txRows.length + 1; r++) {
    txSheet.getCell(r, 2).numFmt = DATE_FMT;
    txSheet.getCell(r, 9).numFmt = TIME_FMT;
    txSheet.getCell(r, 6).numFmt = CURRENCY_FMT;
    for (let c = 14; c <= 19; c++) {
      txSheet.getCell(r, c).numFmt = CURRENCY_FMT;
    }
  }

  if (txRows.length > 0) {
    const lastRow = txRows.length + 1;
    txSheet.addConditionalFormatting({
      ref: `O2:O${lastRow}`,
      rules: [
        {
          type: "cellIs",
          operator: "greaterThan",
          formulae: [0],
          style: { font: { color: { argb: "FF008000" } } },
        },
      ],
    });
    txSheet.addConditionalFormatting({
      ref: `R2:R${lastRow}`,
      rules: [
        {
          type: "cellIs",
          operator: "lessThan",
          formulae: [0],
          style: { font: { color: { argb: "FFC00000" } } },
        },
      ],
    });
  }

  // =========================================================================
  // Sheet 2: Summary
  // =========================================================================
  const summarySheet = workbook.addWorksheet("Summary", {
    views: [{ showGridLines: false, zoomScale: 95 }],
  });

  summarySheet.getRow(1).height = 30;
  summarySheet.mergeCells("A1:H1");
  const titleCell = summarySheet.getCell("A1");
  titleCell.value = "M-PESA Cash-Flow Summary";
  titleCell.font = { bold: true, size: 18, color: { argb: "FFFFFFFF" } };
  titleCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
  titleCell.alignment = { horizontal: "left", vertical: "middle" };

  summarySheet.mergeCells("A2:H2");
  const noteCell = summarySheet.getCell("A2");
  noteCell.value =
    "Money In and Money Out are principal amounts. Transaction charges are separate; Total Debit includes principal and fees.";
  noteCell.font = { italic: true, color: { argb: "FF595959" } };
  noteCell.alignment = { wrapText: true, vertical: "middle" };

  const styleSectionHeader = (cellRef, label) => {
    const cell = summarySheet.getCell(cellRef);
    cell.value = label;
    cell.font = { bold: true, size: 12, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2F75B5" } };
  };

  // Overall Position
  styleSectionHeader("A4", "Overall position");
  const overallRows = overall.map((item) => [
    item.Metric,
    item.type === "datetime" ? toExcelDate(item.Value) : item.Value,
  ]);
  writeTableOrHeader(summarySheet, {
    name: "OverallSummary",
    startRow: 5,
    startCol: 1,
    theme: "TableStyleMedium2",
    headers: ["Metric", "Value"],
    rows: overallRows,
  });

  overall.forEach((item, idx) => {
    const valCell = summarySheet.getCell(6 + idx, 2);
    if (item.type === "datetime") {
      valCell.numFmt = DATETIME_FMT;
    } else if (item.type === "integer") {
      valCell.numFmt = INT_FMT;
    } else if (item.Value != null) {
      valCell.numFmt = CURRENCY_FMT;
    }
  });

  // Breakdown by Transaction Type
  const typeStartRow = 5 + overall.length + 3; // matches Python spacing cleanly
  styleSectionHeader(`A${typeStartRow - 1}`, "Breakdown by transaction type");
  const typeHeaders = [
    "Transaction Type",
    "Count",
    "Amount",
    "Fees",
    "Money In",
    "Money Out",
    "Total Debit",
    "Net Change",
  ];
  const typeRows = byType.map((r) => typeHeaders.map((h) => r[h]));
  writeTableOrHeader(summarySheet, {
    name: "TypeSummary",
    startRow: typeStartRow,
    startCol: 1,
    theme: "TableStyleMedium4",
    headers: typeHeaders,
    rows: typeRows,
  });
  for (let i = 0; i < typeRows.length; i++) {
    const r = typeStartRow + 1 + i;
    summarySheet.getCell(r, 2).numFmt = INT_FMT;
    for (let c = 3; c <= 8; c++) {
      summarySheet.getCell(r, c).numFmt = CURRENCY_FMT;
    }
  }

  // Daily Cash Flow
  const dailyStartRow = typeStartRow + Math.max(typeRows.length, 0) + 4;
  styleSectionHeader(`A${dailyStartRow - 1}`, "Daily cash flow");
  const dailyHeaders = ["Date", "Money In", "Money Out", "Fees", "Net Change"];
  const dailyRows = daily.map((r) => [
    toExcelDateOnly(r.Date),
    r["Money In"],
    r["Money Out"],
    r.Fees,
    r["Net Change"],
  ]);
  writeTableOrHeader(summarySheet, {
    name: "DailySummary",
    startRow: dailyStartRow,
    startCol: 1,
    theme: "TableStyleMedium9",
    headers: dailyHeaders,
    rows: dailyRows,
  });
  for (let i = 0; i < dailyRows.length; i++) {
    const r = dailyStartRow + 1 + i;
    summarySheet.getCell(r, 1).numFmt = DATE_FMT;
    for (let c = 2; c <= 5; c++) {
      summarySheet.getCell(r, c).numFmt = CURRENCY_FMT;
    }
  }

  summarySheet.getColumn(1).width = 40;
  summarySheet.getColumn(2).width = 22;
  for (let c = 3; c <= 8; c++) {
    summarySheet.getColumn(c).width = 18;
  }

  // Embed rendered bar chart at J4 (col 9, row 3 zero-indexed)
  const chartDataUrl = renderSummaryChartPng(byType);
  if (chartDataUrl) {
    const imageId = workbook.addImage({
      base64: chartDataUrl,
      extension: "png",
    });
    summarySheet.addImage(imageId, {
      tl: { col: 9, row: 3 },
      ext: { width: 640, height: 360 },
    });
  }

  // =========================================================================
  // Sheet 3: Unparsed Confirmed
  // =========================================================================
  const unparsedSheet = workbook.addWorksheet("Unparsed Confirmed", {
    views: [{ state: "frozen", ySplit: 1 }],
  });
  const unparsedHeaders = ["Number", "Reason", "Raw Message"];
  const unparsedRows = unparsed.map((r) => [r.Number, r.Reason, r["Raw Message"]]);
  writeTableOrHeader(unparsedSheet, {
    name: "UnparsedConfirmed",
    startRow: 1,
    startCol: 1,
    theme: "TableStyleMedium2",
    headers: unparsedHeaders,
    rows: unparsedRows,
  });
  unparsedSheet.getColumn(1).width = 15;
  unparsedSheet.getColumn(2).width = 34;
  unparsedSheet.getColumn(3).width = 100;

  // =========================================================================
  // Sheet 4: Failed or Cancelled
  // =========================================================================
  const failedSheet = workbook.addWorksheet("Failed or Cancelled", {
    views: [{ state: "frozen", ySplit: 1 }],
  });
  const failedHeaders = ["Status", "Raw Message"];
  const failedRows = nonCompleted.map((r) => [r.Status, r["Raw Message"]]);
  writeTableOrHeader(failedSheet, {
    name: "NonCompleted",
    startRow: 1,
    startCol: 1,
    theme: "TableStyleMedium2",
    headers: failedHeaders,
    rows: failedRows,
  });
  failedSheet.getColumn(1).width = 15;
  failedSheet.getColumn(2).width = 110;

  return workbook;
}

/**
 * Generate the Excel workbook buffer and trigger a browser download.
 */
export async function downloadExcelWorkbook(parsedResult, customFilename = null) {
  const workbook = await buildWorkbook(parsedResult);
  const buffer = await workbook.xlsx.writeBuffer();
  const filename = customFilename || buildOutputFilename();

  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 4000);

  return filename;
}

/**
 * Also export Transactions as CSV for quick copy/import workflows.
 */
export function downloadCsv(parsedResult, customFilename = null) {
  const headers = VISIBLE_COLUMNS;
  const escape = (val) => {
    const str = val == null ? "" : String(val);
    if (/[",\n\r]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };

  const formatDate = (d) => {
    if (!(d instanceof Date)) return "";
    return `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()}`;
  };
  const formatTime = (d) => {
    if (!(d instanceof Date)) return "";
    let h = d.getHours();
    const ampm = h >= 12 ? "PM" : "AM";
    h = h % 12 || 12;
    return `${String(h).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")} ${ampm}`;
  };

  const lines = [headers.map(escape).join(",")];
  for (const row of parsedResult.activity) {
    const vals = headers.map((col) => {
      if (col === "Date Paid") return formatDate(row._Timestamp);
      if (col === "Time") return formatTime(row._Timestamp);
      return row[col];
    });
    lines.push(vals.map(escape).join(","));
  }

  const filename =
    customFilename || buildOutputFilename().replace(/\.xlsx$/i, ".csv");
  const blob = new Blob(["\uFEFF" + lines.join("\r\n")], {
    type: "text/csv;charset=utf-8",
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 4000);
  return filename;
}
