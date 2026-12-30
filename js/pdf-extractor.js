/**
 * Client-side PDF decryption and coordinate-aware M-PESA table / text extractor.
 *
 * Uses vendored Mozilla PDF.js (vendor/pdf.min.mjs) so sensitive M-PESA PDFs and
 * passwords are decrypted strictly in local browser memory and never leave the device.
 */

import * as pdfjsLib from "../vendor/pdf.min.mjs";
import {
  normaliseWhitespace,
  parseAnyText,
  parseSmsTransactions,
  parseStatementRows,
} from "./parser.js";

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  "../vendor/pdf.worker.min.mjs",
  import.meta.url
).href;

export class PdfPasswordError extends Error {
  constructor(code, message) {
    super(message);
    this.name = "PdfPasswordError";
    this.code = code; // "PASSWORD_REQUIRED" | "INCORRECT_PASSWORD"
  }
}

const RECEIPT_CODE_REGEX = /^(?=[A-Z0-9]{8,14}$)(?=.*\d)(?=.*[A-Z])[A-Z0-9]+$/i;
const FOOTER_OR_HEADER_NOISE =
  /^(?:Page\s+\d+\s+of\s+\d+|Disclaimer\b|Safaricom\b|This\s+statement\b|For\s+any\s+queries|Customer\s+Care|M-?PESA\s+STATEMENT|DETAILED\s+STATEMENT|SUMMARY\b|TRANSACTION\s+TYPE\b|TOTAL\s+[\d,.-]+)|For\s+self-help\s+dial|www\.safaricom\.co\.ke|@SafaricomPLC|Terms\s+and\s+conditions\s+apply/i;

/**
 * Group PDF text items into horizontal visual lines sorted top-to-bottom, left-to-right.
 */
function buildVisualLines(items, yTolerance = 3.2) {
  const tokens = [];
  for (const item of items) {
    if (!item || typeof item.str !== "string") continue;
    const text = item.str.replace(/\u00a0|\u202f/g, " ");
    if (!text.trim()) continue;
    const x = item.transform ? item.transform[4] : 0;
    const y = item.transform ? item.transform[5] : 0;
    const width = typeof item.width === "number" ? Math.abs(item.width) : text.length * 5;
    const height = item.transform ? Math.abs(item.transform[3]) || item.height || 10 : 10;
    tokens.push({ str: text.trim(), x, y, width, height });
  }

  // Sort top-to-bottom (higher Y first in PDF coordinates), then left-to-right
  tokens.sort((a, b) => {
    if (Math.abs(b.y - a.y) > yTolerance) return b.y - a.y;
    return a.x - b.x;
  });

  const lines = [];
  for (const token of tokens) {
    let targetLine = null;
    for (let i = lines.length - 1; i >= 0; i--) {
      if (Math.abs(lines[i].y - token.y) <= yTolerance) {
        targetLine = lines[i];
        break;
      }
      // Because tokens are sorted descending by Y, once diff exceeds tolerance we can stop
      if (lines[i].y - token.y > yTolerance) break;
    }
    if (!targetLine) {
      targetLine = { y: token.y, items: [] };
      lines.push(targetLine);
    }
    targetLine.items.push(token);
  }

  for (const line of lines) {
    line.items.sort((a, b) => a.x - b.x);
    line.text = normaliseWhitespace(line.items.map((it) => it.str).join(" "));
  }
  return lines;
}

/**
 * Extract statement metadata (Customer Name, Mobile Number, Statement Period, Date)
 * from the top section of page 1.
 */
function extractStatementMetadata(firstPageLines) {
  const metadata = {};
  const joinedLines = firstPageLines.map((l) => l.text);

  for (let i = 0; i < joinedLines.length; i++) {
    const line = joinedLines[i];
    if (/DETAILED\s+STATEMENT/i.test(line)) break;

    const nameMatch = line.match(
      /Customer\s+Name\s*:?\s*(.+?)(?=\s+(?:Mobile|Date|Request|Statement|Email)|$)/i
    );
    if (nameMatch && !metadata.customerName) {
      metadata.customerName = normaliseWhitespace(nameMatch[1]);
    }

    const phoneMatch = line.match(/Mobile\s+Number\s*:?\s*([+\d* ]{7,16})/i);
    if (phoneMatch && !metadata.mobileNumber) {
      metadata.mobileNumber = normaliseWhitespace(phoneMatch[1]);
    }

    const dateMatch = line.match(
      /(?:Date\s+of\s+Statement|Request\s+Date)\s*:?\s*(.+?)(?=\s+(?:Statement\s+Period|Mobile|Email)|$)/i
    );
    if (dateMatch && !metadata.statementDate) {
      metadata.statementDate = normaliseWhitespace(dateMatch[1]);
    }

    const periodMatch = line.match(/Statement\s+Period\s*:?\s*(.+?)(?=\s+(?:Request|Date)|$)/i);
    if (periodMatch && !metadata.statementPeriod) {
      metadata.statementPeriod = normaliseWhitespace(periodMatch[1]);
    }
  }

  return metadata;
}

/**
 * Detect the Safaricom statement column header row and compute X-boundaries
 * for the 7 standard columns:
 * receiptNo, completionTime, details, status, paidIn, withdrawn, balance
 *
 * Handles both centered Safaricom headers (where Details text starts far left of the
 * centered "Details" heading, and right-aligned numbers extend past their headings)
 * and left-aligned / two-line wrapped headers.
 */
function detectTableHeader(line) {
  const lower = line.text.toLowerCase();
  if (
    !(
      lower.includes("receipt") &&
      lower.includes("details") &&
      (lower.includes("paid") || lower.includes("withdrawn") || lower.includes("balance"))
    )
  ) {
    return null;
  }

  // Merge adjacent header tokens that belong to the same multi-word column label
  // e.g., ["Receipt", "No."], ["Completion", "Time"], ["Transaction", "Status"], ["Paid", "In"]
  const clusters = [];
  for (const item of line.items) {
    const prev = clusters[clusters.length - 1];
    if (prev && item.x - prev.endX < 12) {
      prev.text = `${prev.text} ${item.str}`;
      prev.endX = Math.max(prev.endX, item.x + item.width);
    } else {
      clusters.push({
        text: item.str,
        startX: item.x,
        endX: item.x + item.width,
      });
    }
  }

  const colMatchers = [
    { key: "receiptNo", regex: /receipt/i },
    { key: "completionTime", regex: /completion|time|date/i },
    { key: "details", regex: /details|description/i },
    { key: "status", regex: /status|transaction/i },
    { key: "paidIn", regex: /paid\s*in|^paid$|credit/i },
    { key: "withdrawn", regex: /withdrawn|paid\s*out|debit/i },
    { key: "balance", regex: /balance/i },
  ];

  const found = [];
  for (const cluster of clusters) {
    for (const matcher of colMatchers) {
      if (matcher.regex.test(cluster.text) && !found.some((f) => f.key === matcher.key)) {
        found.push({
          key: matcher.key,
          startX: cluster.startX,
          endX: cluster.endX,
          centerX: (cluster.startX + cluster.endX) / 2,
        });
        break;
      }
    }
  }

  if (found.length < 5) return null;
  found.sort((a, b) => a.startX - b.startX);

  // Compute exact inter-column split points first so adjacent columns never overlap or gap
  const splits = [-Infinity];
  for (let i = 0; i < found.length - 1; i++) {
    const left = found[i];
    const right = found[i + 1];
    let split = (left.endX + right.startX) / 2;

    if (left.key === "completionTime" && right.key === "details") {
      // Safaricom centers the "Details" heading inside a wide column while left-aligning
      // body text immediately after Completion Time (~3-6pt past completionTime.endX).
      split = Math.min(left.endX + 3.5, right.startX - 4);
    } else if (left.key === "details" && right.key === "status") {
      split = right.startX - 4;
    } else if (
      (left.key === "paidIn" && right.key === "withdrawn") ||
      (left.key === "withdrawn" && right.key === "balance")
    ) {
      // Right-aligned numbers extend past their centered header right edge; lean closer
      // to the next column's startX when there is generous whitespace.
      split = Math.max(split, right.startX - 12);
    }

    splits.push(split);
  }
  splits.push(Infinity);

  return found.map((col, idx) => ({
    ...col,
    minX: splits[idx],
    maxX: splits[idx + 1],
  }));
}

/**
 * Skip wrapped second line of a two-line table header (e.g. "No. Time Status In").
 */
function isWrappedHeaderContinuation(text) {
  const words = normaliseWhitespace(text)
    .toLowerCase()
    .split(/\s+/)
    .filter(Boolean);
  if (words.length === 0 || words.length > 5) return false;
  const headerFragments = new Set(["no.", "no", "time", "status", "in", "out", "details", "balance"]);
  return words.every((w) => headerFragments.has(w));
}

/**
 * Assign each token on a visual line to one of the detected table columns.
 */
function mapLineToColumns(line, columns) {
  const buckets = {};
  for (const col of columns) {
    buckets[col.key] = [];
  }

  for (const item of line.items) {
    const isNumericCol = (key) => key === "paidIn" || key === "withdrawn" || key === "balance";
    const centerX = item.x + item.width / 2;

    let assigned = null;
    for (const col of columns) {
      const probeX = isNumericCol(col.key) ? centerX : item.x + Math.min(item.width * 0.25, 8);
      if (probeX >= col.minX && probeX < col.maxX) {
        assigned = col.key;
        break;
      }
    }
    if (!assigned) {
      // Fallback to nearest column center
      let bestDist = Infinity;
      for (const col of columns) {
        const dist = Math.abs(centerX - col.centerX);
        if (dist < bestDist) {
          bestDist = dist;
          assigned = col.key;
        }
      }
    }
    buckets[assigned].push(item.str);
  }

  const out = {};
  for (const col of columns) {
    out[col.key] = normaliseWhitespace(buckets[col.key].join(" "));
  }
  return out;
}

/**
 * Extract structured Safaricom statement rows across all pages using detected column geometry.
 */
function extractTableRowsFromPages(pagesLines) {
  let activeColumns = null;
  const rows = [];
  let currentRow = null;

  const flush = () => {
    if (currentRow) {
      rows.push(currentRow);
      currentRow = null;
    }
  };

  for (const pageLines of pagesLines) {
    for (const line of pageLines) {
      if (!line.text) continue;

      const headerCols = detectTableHeader(line);
      if (headerCols) {
        flush();
        activeColumns = headerCols;
        continue;
      }

      if (!activeColumns) continue;

      if (!currentRow && isWrappedHeaderContinuation(line.text)) {
        continue;
      }

      if (FOOTER_OR_HEADER_NOISE.test(line.text)) {
        flush();
        continue;
      }

      const cells = mapLineToColumns(line, activeColumns);
      const candidateReceipt = (cells.receiptNo || "").split(/\s+/)[0] || "";
      const hasRowFields = Boolean(
        cells.completionTime || cells.status || cells.paidIn || cells.withdrawn || cells.balance
      );

      if (RECEIPT_CODE_REGEX.test(candidateReceipt) && hasRowFields) {
        flush();
        currentRow = {
          receiptNo: candidateReceipt.toUpperCase(),
          completionTime: cells.completionTime || "",
          details: cells.details || "",
          status: cells.status || "",
          paidIn: cells.paidIn || "",
          withdrawn: cells.withdrawn || "",
          balance: cells.balance || "",
          rawLine: line.text,
        };
      } else if (currentRow) {
        // Continuation line (wrapped Details or wrapped Completion Time)
        if (cells.completionTime) {
          currentRow.completionTime = normaliseWhitespace(
            `${currentRow.completionTime} ${cells.completionTime}`
          );
        }
        if (cells.details) {
          currentRow.details = normaliseWhitespace(`${currentRow.details} ${cells.details}`);
        }
        if (cells.status && !currentRow.status) {
          currentRow.status = cells.status;
        }
        if (cells.paidIn && !currentRow.paidIn) {
          currentRow.paidIn = cells.paidIn;
        }
        if (cells.withdrawn && !currentRow.withdrawn) {
          currentRow.withdrawn = cells.withdrawn;
        }
        if (cells.balance && !currentRow.balance) {
          currentRow.balance = cells.balance;
        }
        currentRow.rawLine = normaliseWhitespace(`${currentRow.rawLine} ${line.text}`);
      }
    }
    // Note: we flush at the end of a page only if a footer appeared; if a detail wrapped across pages,
    // the repeated header on the next page will flush it cleanly.
  }
  flush();

  return rows;
}

/**
 * Open, decrypt (if password-protected), and parse an M-PESA PDF ArrayBuffer.
 *
 * @param {ArrayBuffer} arrayBuffer Raw PDF file bytes (will be cloned safely for retries)
 * @param {string} [password] Optional PDF unlock password
 * @param {(info: {page: number, totalPages: number}) => void} [onProgress]
 */
export async function extractAndParsePdf(arrayBuffer, password = "", onProgress = null) {
  let pdfDoc;
  try {
    // Always clone via slice(0) so PDF.js worker transfer does not detach the caller's buffer
    const loadingTask = pdfjsLib.getDocument({
      data: new Uint8Array(arrayBuffer.slice(0)),
      password: password || undefined,
    });
    pdfDoc = await loadingTask.promise;
  } catch (err) {
    if (err && err.name === "PasswordException") {
      if (err.code === pdfjsLib.PasswordResponses.INCORRECT_PASSWORD || err.code === 2) {
        throw new PdfPasswordError(
          "INCORRECT_PASSWORD",
          "Incorrect PDF password. Please check your National ID / M-PESA statement passcode and try again."
        );
      }
      throw new PdfPasswordError(
        "PASSWORD_REQUIRED",
        "This PDF is password-protected. Enter the statement password to unlock it."
      );
    }
    throw new Error(
      err && err.message
        ? `Could not read PDF file: ${err.message}`
        : "Could not read PDF file. Make sure it is a valid PDF document."
    );
  }

  const totalPages = pdfDoc.numPages;
  const pagesLines = [];
  const allTextLines = [];

  try {
    for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
      if (onProgress) onProgress({ page: pageNum, totalPages });
      const page = await pdfDoc.getPage(pageNum);
      const textContent = await page.getTextContent();
      const visualLines = buildVisualLines(textContent.items);
      pagesLines.push(visualLines);
      for (const line of visualLines) {
        allTextLines.push(line.text);
      }
    }
  } finally {
    await pdfDoc.destroy();
  }

  const metadata = pagesLines.length > 0 ? extractStatementMetadata(pagesLines[0]) : {};
  const fullText = allTextLines.join("\n");

  // 1. Try coordinate-aware Safaricom tabular statement extraction first
  const tableRows = extractTableRowsFromPages(pagesLines);
  if (tableRows.length > 0) {
    const parsed = parseStatementRows(tableRows, metadata);
    return {
      ...parsed,
      pageCount: totalPages,
      rawTextSample: fullText.slice(0, 4000),
    };
  }

  // 2. Check for SMS-export style messages inside the PDF
  const smsParsed = parseSmsTransactions(fullText);
  if (
    smsParsed.activity.length > 0 ||
    smsParsed.unparsed.length > 0 ||
    smsParsed.nonCompleted.length > 0
  ) {
    return {
      ...smsParsed,
      metadata,
      pageCount: totalPages,
      rawTextSample: fullText.slice(0, 4000),
    };
  }

  // 3. Fallback line-based statement parser
  const fallback = parseAnyText(fullText);
  return {
    ...fallback,
    metadata,
    pageCount: totalPages,
    rawTextSample: fullText.slice(0, 4000),
  };
}
