/**
 * M-PESA SMS & Safaricom PDF Statement Parser.
 *
 * Faithful browser/ES-module port of mpesa_parser.py, extended to also parse
 * official Safaricom M-PESA tabular PDF statements (including multi-line details,
 * transaction charge row pairing, and statement metadata extraction).
 */

export const TRANSACTION_ID_PATTERN = /^(?<id>[A-Z0-9]{10})\s+Confirmed\.\s*(?<body>.*)$/i;
const MONEY_SRC = String.raw`Ksh\s*(?<amount>[\d,]+(?:\.\d{2})?)`;
const DATE_TIME_SRC = String.raw`(?<date>\d{1,2}\/\d{1,2}\/\d{2,4})(?:\s+at)?\s+(?<time>\d{1,2}:\d{2}\s*[AP]M)`;

export const SEND_OR_PAY_PATTERN = new RegExp(
  `${MONEY_SRC}\\s+(?<verb>sent\\s+to|paid\\s+to)\\s+(?<details>.+?)\\s*\\.?\\s+on\\s+${DATE_TIME_SRC}`,
  "i"
);
export const RECEIVED_PATTERN = new RegExp(
  `(?:You\\s+have\\s+)?received\\s+${MONEY_SRC}\\s+from\\s+(?<details>.+?)\\s+on\\s+${DATE_TIME_SRC}`,
  "i"
);
export const WITHDRAWAL_PATTERN = new RegExp(
  `on\\s+${DATE_TIME_SRC}\\s*Withdraw\\s+${MONEY_SRC}\\s+from\\s+(?<details>.+?)(?=\\s+New\\s+M-PESA\\s+balance|$)`,
  "i"
);
export const DEPOSIT_PATTERN = new RegExp(
  `${MONEY_SRC}\\s+(?:deposited\\s+(?:to|into)\\s+(?:your\\s+)?M-PESA(?:\\s+account)?|paid\\s+in\\s+to\\s+M-PESA)\\s+by\\s+(?<details>.+?)\\s+on\\s+${DATE_TIME_SRC}`,
  "i"
);
export const AIRTIME_PATTERN = new RegExp(
  `${MONEY_SRC}(?:\\s+of)?\\s+airtime\\s+(?:purchased|bought)(?:\\s+for\\s+(?<details>.+?))?\\s+on\\s+${DATE_TIME_SRC}`,
  "i"
);
export const BALANCE_ENQUIRY_PATTERN = new RegExp(
  `account\\s+balance\\s+was:.*?Ksh\\s*(?<balance>[\\d,]+(?:\\.\\d{2})?)\\s+on\\s+${DATE_TIME_SRC}`,
  "i"
);

export const NEW_BALANCE_PATTERN = /New\s+M-PESA\s+balance\s+is\s+Ksh\s*([\d,]+(?:\.\d{2})?)/i;
export const TRANSACTION_COST_PATTERN = /Transaction\s+cost,?\s*Ksh\s*([\d,]+(?:\.\d{2})?)/i;
export const ACCOUNT_REFERENCE_PATTERN = /^(?<party>.+?)\s+for\s+account\s+(?<reference>.+)$/i;
export const AGENT_PATTERN = /^(?<number>\d{5,8})\s*-\s*(?<party>.+)$/;
export const PHONE_PATTERN = /^(?<party>.*?)\s+(?<phone>(?:\+?\d{10,12}|\d{4}\*{3,6}\d{3}|\d{3,6}\*{3,6}\d{2,4}))$/;
export const NON_COMPLETED_PATTERN = /^(?:Failed\.|You\s+have\s+cancelled|Transaction\s+(?:failed|cancelled))/i;

export const VISIBLE_COLUMNS = [
  "Day of the Week",
  "Date Paid",
  "Number",
  "Payee",
  "Account",
  "Amount",
  "Memo",
  "Class",
  "Time",
  "Transaction Type",
  "Direction",
  "Phone / Agent Number",
  "Reference",
  "Transaction Cost",
  "Money In",
  "Money Out",
  "Total Debit",
  "Net M-PESA Change",
  "Balance After",
  "Internal Transfer",
  "Raw Message",
];

const WEEKDAYS = [
  "Sunday",
  "Monday",
  "Tuesday",
  "Wednesday",
  "Thursday",
  "Friday",
  "Saturday",
];

const SHORT_MONTHS = [
  "Jan", "Feb", "Mar", "Apr", "May", "Jun",
  "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];

/**
 * Collapse spaces, including non-breaking spaces from phone/PDF exports.
 */
export function normaliseWhitespace(value) {
  if (value == null) return "";
  return String(value)
    .replace(/\u00a0|\u202f/g, " ")
    .trim()
    .replace(/\s+/g, " ");
}

/**
 * Convert an M-PESA amount such as '6,250.00' or '-500.00' to a number.
 */
export function money(value) {
  if (value == null) return 0.0;
  if (typeof value === "number") return Number.isFinite(value) ? value : 0.0;
  const cleaned = String(value)
    .replace(/Ksh/gi, "")
    .replace(/[,\s]/g, "")
    .trim();
  if (!cleaned || cleaned === "-" || cleaned === "--") return 0.0;
  const parsed = Number.parseFloat(cleaned);
  return Number.isFinite(parsed) ? parsed : 0.0;
}

/**
 * Parse M-PESA SMS day/month/year and 12-hour time format.
 */
export function parseSmsTimestamp(dateText, timeText) {
  const [dayStr, monthStr, yearStr] = dateText.split("/");
  const day = Number.parseInt(dayStr, 10);
  const month = Number.parseInt(monthStr, 10);
  const year = yearStr.length === 4 ? Number.parseInt(yearStr, 10) : 2000 + Number.parseInt(yearStr, 10);

  const timeNorm = normaliseWhitespace(timeText).toUpperCase();
  const timeMatch = timeNorm.match(/^(\d{1,2}):(\d{2})\s*([AP]M)$/);
  if (!timeMatch) {
    throw new Error(`Invalid M-PESA time: ${timeText}`);
  }
  let hours = Number.parseInt(timeMatch[1], 10);
  const minutes = Number.parseInt(timeMatch[2], 10);
  const meridiem = timeMatch[3];
  if (meridiem === "PM" && hours !== 12) hours += 12;
  if (meridiem === "AM" && hours === 12) hours = 0;

  return new Date(year, month - 1, day, hours, minutes, 0, 0);
}

/**
 * Parse Safaricom PDF statement completion timestamps.
 * Supports:
 * - YYYY-MM-DD HH:MM:SS (most common in Safaricom M-PESA PDFs)
 * - YYYY-MM-DD HH:MM
 * - DD/MM/YYYY HH:MM:SS / DD-MM-YYYY HH:MM:SS
 * - DD/MM/YYYY HH:MM AM/PM
 */
export function parseStatementTimestamp(raw) {
  const text = normaliseWhitespace(raw);
  if (!text) return null;

  // ISO-like: 2025-11-04 18:19:05 or 2025-11-04 06:19:05 PM
  let m = text.match(
    /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*([AP]M))?)?$/i
  );
  if (m) {
    const year = Number.parseInt(m[1], 10);
    const month = Number.parseInt(m[2], 10);
    const day = Number.parseInt(m[3], 10);
    let hours = m[4] ? Number.parseInt(m[4], 10) : 0;
    const minutes = m[5] ? Number.parseInt(m[5], 10) : 0;
    const seconds = m[6] ? Number.parseInt(m[6], 10) : 0;
    const meridiem = m[7] ? m[7].toUpperCase() : null;
    if (meridiem === "PM" && hours !== 12) hours += 12;
    if (meridiem === "AM" && hours === 12) hours = 0;
    return new Date(year, month - 1, day, hours, minutes, seconds, 0);
  }

  // Day-first: 04/11/2025 18:19:05 or 04-11-2025 6:19 PM
  m = text.match(
    /^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:\s+(?:at\s+)?(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*([AP]M))?)?$/i
  );
  if (m) {
    const day = Number.parseInt(m[1], 10);
    const month = Number.parseInt(m[2], 10);
    const yearRaw = m[3];
    const year = yearRaw.length === 4 ? Number.parseInt(yearRaw, 10) : 2000 + Number.parseInt(yearRaw, 10);
    let hours = m[4] ? Number.parseInt(m[4], 10) : 0;
    const minutes = m[5] ? Number.parseInt(m[5], 10) : 0;
    const seconds = m[6] ? Number.parseInt(m[6], 10) : 0;
    const meridiem = m[7] ? m[7].toUpperCase() : null;
    if (meridiem === "PM" && hours !== 12) hours += 12;
    if (meridiem === "AM" && hours === 12) hours = 0;
    return new Date(year, month - 1, day, hours, minutes, seconds, 0);
  }

  return null;
}

/**
 * Split counterparty, phone/agent number, and account reference from SMS details.
 */
export function splitPartyDetails(details) {
  let text = normaliseWhitespace(details).replace(/^[.\s]+|[.\s]+$/g, "");
  let reference = "";

  const referenceMatch = text.match(ACCOUNT_REFERENCE_PATTERN);
  if (referenceMatch) {
    text = referenceMatch.groups.party.replace(/^[.\s]+|[.\s]+$/g, "");
    reference = referenceMatch.groups.reference.replace(/^[.\s]+|[.\s]+$/g, "");
  }

  const agentMatch = text.match(AGENT_PATTERN);
  if (agentMatch) {
    return [
      agentMatch.groups.party.replace(/^[.\s]+|[.\s]+$/g, ""),
      agentMatch.groups.number,
      reference,
    ];
  }

  const phoneMatch = text.match(PHONE_PATTERN);
  if (phoneMatch) {
    return [
      phoneMatch.groups.party.replace(/^[.\s]+|[.\s]+$/g, ""),
      phoneMatch.groups.phone,
      reference,
    ];
  }

  return [text, "", reference];
}

/**
 * Classify sent/paid SMS messages while keeping ZIIDI transfers separate.
 */
export function classifyOutgoing(verb, party, reference) {
  if (party.toLowerCase() === "ziidi") {
    return ["Transfer to ZIIDI", true];
  }
  if (verb.toLowerCase().startsWith("paid")) {
    return ["Buy Goods / Till", false];
  }
  if (reference) {
    return ["Pay Bill", false];
  }
  return ["Send Money", false];
}

/**
 * Build one standardized transaction row matching mpesa_parser.py's 21 columns.
 */
export function buildRecord({
  transactionId,
  timestamp,
  transactionType,
  direction,
  amount,
  party,
  phoneOrAgent,
  reference,
  fee,
  balanceAfter,
  internalTransfer,
  rawMessage,
  sourceOrder,
}) {
  const moneyIn = direction === "In" ? amount : 0.0;
  const moneyOut = direction === "Out" ? amount : 0.0;
  const totalDebit = moneyOut + fee;
  const netChange = moneyIn - totalDebit;
  const memo = transactionType + (reference ? `; reference ${reference}` : "");

  return {
    "Day of the Week": WEEKDAYS[timestamp.getDay()],
    "Date Paid": timestamp,
    "Number": transactionId,
    "Payee": party,
    "Account": "",
    "Amount": round2(amount),
    "Memo": memo,
    "Class": "",
    "Time": timestamp,
    "Transaction Type": transactionType,
    "Direction": direction,
    "Phone / Agent Number": phoneOrAgent,
    "Reference": reference,
    "Transaction Cost": round2(fee),
    "Money In": round2(moneyIn),
    "Money Out": round2(moneyOut),
    "Total Debit": round2(totalDebit),
    "Net M-PESA Change": round2(netChange),
    "Balance After": balanceAfter == null ? null : round2(balanceAfter),
    "Internal Transfer": internalTransfer ? "Yes" : "No",
    "Raw Message": rawMessage,
    _Timestamp: timestamp,
    _SourceOrder: sourceOrder,
  };
}

function round2(n) {
  return Math.round((n + Number.EPSILON) * 100) / 100;
}

/**
 * Parse one confirmed M-PESA SMS message; return null for unknown formats.
 */
export function parseConfirmedMessage(transactionId, body, rawMessage, sourceOrder) {
  const feeMatch = body.match(TRANSACTION_COST_PATTERN);
  const fee = feeMatch ? money(feeMatch[1]) : 0.0;
  const balanceMatch = body.match(NEW_BALANCE_PATTERN);
  const balanceAfter = balanceMatch ? money(balanceMatch[1]) : null;

  let match = body.match(WITHDRAWAL_PATTERN);
  if (match) {
    const [party, phoneOrAgent, reference] = splitPartyDetails(match.groups.details);
    return buildRecord({
      transactionId,
      timestamp: parseSmsTimestamp(match.groups.date, match.groups.time),
      transactionType: "Cash Withdrawal",
      direction: "Out",
      amount: money(match.groups.amount),
      party,
      phoneOrAgent,
      reference,
      fee,
      balanceAfter,
      internalTransfer: false,
      rawMessage,
      sourceOrder,
    });
  }

  match = body.match(RECEIVED_PATTERN);
  if (match) {
    const [party, phoneOrAgent, reference] = splitPartyDetails(match.groups.details);
    const fromZiidi = party.toLowerCase() === "ziidi";
    return buildRecord({
      transactionId,
      timestamp: parseSmsTimestamp(match.groups.date, match.groups.time),
      transactionType: fromZiidi ? "Transfer from ZIIDI" : "Money Received",
      direction: "In",
      amount: money(match.groups.amount),
      party,
      phoneOrAgent,
      reference,
      fee,
      balanceAfter,
      internalTransfer: fromZiidi,
      rawMessage,
      sourceOrder,
    });
  }

  match = body.match(DEPOSIT_PATTERN);
  if (match) {
    const [party, phoneOrAgent, reference] = splitPartyDetails(match.groups.details);
    return buildRecord({
      transactionId,
      timestamp: parseSmsTimestamp(match.groups.date, match.groups.time),
      transactionType: "Cash Deposit",
      direction: "In",
      amount: money(match.groups.amount),
      party,
      phoneOrAgent,
      reference,
      fee,
      balanceAfter,
      internalTransfer: false,
      rawMessage,
      sourceOrder,
    });
  }

  match = body.match(AIRTIME_PATTERN);
  if (match) {
    const [party, phoneOrAgent, reference] = splitPartyDetails(
      match.groups.details || "Safaricom Airtime"
    );
    return buildRecord({
      transactionId,
      timestamp: parseSmsTimestamp(match.groups.date, match.groups.time),
      transactionType: "Airtime Purchase",
      direction: "Out",
      amount: money(match.groups.amount),
      party,
      phoneOrAgent,
      reference,
      fee,
      balanceAfter,
      internalTransfer: false,
      rawMessage,
      sourceOrder,
    });
  }

  match = body.match(SEND_OR_PAY_PATTERN);
  if (match) {
    const [party, phoneOrAgent, reference] = splitPartyDetails(match.groups.details);
    const [transactionType, internalTransfer] = classifyOutgoing(
      match.groups.verb,
      party,
      reference
    );
    return buildRecord({
      transactionId,
      timestamp: parseSmsTimestamp(match.groups.date, match.groups.time),
      transactionType,
      direction: "Out",
      amount: money(match.groups.amount),
      party,
      phoneOrAgent,
      reference,
      fee,
      balanceAfter,
      internalTransfer,
      rawMessage,
      sourceOrder,
    });
  }

  match = body.match(BALANCE_ENQUIRY_PATTERN);
  if (match) {
    return buildRecord({
      transactionId,
      timestamp: parseSmsTimestamp(match.groups.date, match.groups.time),
      transactionType: "Balance Enquiry",
      direction: "Information",
      amount: 0.0,
      party: "M-PESA",
      phoneOrAgent: "",
      reference: "",
      fee,
      balanceAfter: money(match.groups.balance),
      internalTransfer: false,
      rawMessage,
      sourceOrder,
    });
  }

  return null;
}

/**
 * Parse M-PESA SMS text exports (1:1 parity with mpesa_parser.py).
 */
export function parseSmsTransactions(text) {
  const records = [];
  const unparsed = [];
  const nonCompleted = [];

  // Pre-join lines that belong to the same SMS when exported from PDF with wrapping
  const rawLines = String(text).split(/\r?\n/);
  const logicalLines = [];
  for (const rawLine of rawLines) {
    const line = normaliseWhitespace(rawLine);
    if (!line) continue;
    if (
      TRANSACTION_ID_PATTERN.test(line) ||
      NON_COMPLETED_PATTERN.test(line)
    ) {
      logicalLines.push(line);
    } else if (
      logicalLines.length > 0 &&
      (TRANSACTION_ID_PATTERN.test(logicalLines[logicalLines.length - 1]) ||
        NON_COMPLETED_PATTERN.test(logicalLines[logicalLines.length - 1]))
    ) {
      // Only append wrapped continuation if it looks like part of an SMS message
      // (avoid gluing unrelated page footers like "Page 1 of 3")
      if (!/^Page\s+\d+\s+of\s+\d+$/i.test(line)) {
        logicalLines[logicalLines.length - 1] += " " + line;
      }
    } else {
      logicalLines.push(line);
    }
  }

  logicalLines.forEach((line, idx) => {
    const sourceOrder = idx + 1;
    const confirmedMatch = line.match(TRANSACTION_ID_PATTERN);
    if (confirmedMatch) {
      const id = confirmedMatch.groups.id.toUpperCase();
      const body = confirmedMatch.groups.body;
      let record = null;
      try {
        record = parseConfirmedMessage(id, body, line, sourceOrder);
      } catch {
        record = null;
      }
      if (record === null) {
        unparsed.push({
          Number: id,
          Reason: "Confirmed format not yet recognised",
          "Raw Message": line,
        });
      } else {
        records.push(record);
      }
      return;
    }

    if (NON_COMPLETED_PATTERN.test(line)) {
      const status = line.toLowerCase().startsWith("failed") ? "Failed" : "Cancelled";
      nonCompleted.push({ Status: status, "Raw Message": line });
    }
  });

  records.sort(compareRecordsChronologically);

  return {
    sourceFormat: "sms",
    metadata: {},
    activity: records,
    unparsed,
    nonCompleted,
  };
}

/**
 * Determine if a Safaricom PDF statement row is a transaction fee / charge row.
 */
function isChargeRow(details, paidIn, withdrawn) {
  if (paidIn > 0 || withdrawn <= 0) return false;
  return /\b(?:charge|fee|tariff|transaction\s+cost|excise\s+duty)\b/i.test(details);
}

/**
 * Extract counterparty, phone/agent/till/paybill number, and account reference
 * from official Safaricom M-PESA PDF Statement "Details" text.
 */
export function parseStatementDetails(details, paidIn, withdrawn) {
  const clean = normaliseWhitespace(details);
  const lower = clean.toLowerCase();

  let reference = "";
  let working = clean;

  // Extract explicit account / mobile reference cleanly without clipping words like "Account"
  // e.g. "Equity Paybill Account Acc. 0766103120", "KPLC PREPAID Acc. 14234567890",
  // "AIRTEL MONEY. for Mobile No. 254751864245"
  const accMatch = working.match(
    /(?:\s+\bAcc\.\s*|\s+\bAccount\s+No\.?\s*|\s+\bfor\s+(?:account|Mobile\s+No\.?)\s+)[:#-]?\s*(.+)$/i
  );
  if (accMatch) {
    reference = accMatch[1].trim().replace(/[.\s]+$/, "");
    working = working.slice(0, accMatch.index).trim();
  }

  // Classify transaction type & direction
  const direction = paidIn > 0 ? "In" : withdrawn > 0 ? "Out" : "Information";
  let transactionType = direction === "In" ? "Money Received" : "Send Money";
  let internalTransfer = false;

  if (/\bziidi\b/i.test(clean)) {
    transactionType = direction === "In" ? "Transfer from ZIIDI" : "Transfer to ZIIDI";
    internalTransfer = true;
  } else if (/\breversal\b/i.test(lower)) {
    transactionType = "Reversal";
  } else if (/\bod\s+loan\s+repayment\b|\bfuliza\b.*\brepayment\b/i.test(lower)) {
    transactionType = "Fuliza Repayment";
  } else if (/\boverdraft\s+of\s+credit\s+party\b/i.test(lower)) {
    transactionType = "Fuliza / Overdraft";
  } else if (/\b(?:m-shwari|mshwari|kcb\s*m-?pesa|lock\s+savings)\b/i.test(lower)) {
    transactionType = direction === "In" ? "Transfer from Savings" : "Transfer to Savings";
    internalTransfer = true;
  } else if (/\b(?:withdraw|withdrawal)\b/i.test(lower) && direction === "Out") {
    transactionType = "Cash Withdrawal";
  } else if (/\b(?:deposit|cash\s+in)\b/i.test(lower) && direction === "In") {
    transactionType = "Cash Deposit";
  } else if (/\b(?:airtime|bundle|safaricom\s+offers)\b/i.test(lower)) {
    transactionType = "Airtime Purchase";
  } else if (
    /\b(?:pay\s*bill|paybill|utility|online\s+payment)\b/i.test(lower) ||
    (direction === "Out" && reference !== "" && !/\boffnet\b/i.test(lower))
  ) {
    transactionType = "Pay Bill";
  } else if (
    /\b(?:merchant\s+payment|buy\s+goods|lipa\s+na\s+m-?pesa|till\s+number|pos\s+purchase)\b/i.test(
      lower
    )
  ) {
    transactionType = "Buy Goods / Till";
  } else if (isChargeRow(clean, paidIn, withdrawn)) {
    transactionType = "Transaction Charge";
  } else if (direction === "In") {
    transactionType = "Money Received";
  } else if (direction === "Out") {
    transactionType = "Send Money";
  } else {
    transactionType = "Balance Enquiry";
  }

  // Strip common Safaricom statement prefixes to isolate counterparty + number
  let partyBlock = working
    .replace(
      /^(?:Customer\s+Transfer(?:\s+of\s+Funds)?(?:\s+Fuliza\s+M-?Pesa)?\s+to|Customer\s+Payment\s+to\s+Small\s+Business(?:\s+Fuliza\s+M-?Pesa)?\s+to|Small\s+Business\s+Transfer\s+to|Offnet\s+C2B\s+Transfer\s+to|Funds\s+received\s+from|Transfer\s+from\s+Bank|Business\s+Payment\s+from|Salary\s+Payment\s+from|B2C\s+Payment\s+from|Promotion\s+Payment\s+from|Unit\s+Trust\s+Invest\s+To|Unit\s+Trust\s+Withdraw\s+From|Pay\s*Bill(?:\s+Online)?(?:\s+Fuliza\s+M-?Pesa)?\s+to|Merchant\s+Payment(?:\s+Online)?(?:\s+Fuliza\s+M-?Pesa)?\s+to|Buy\s+Goods(?:\s+Online)?\s+to|Customer\s+Withdrawal\s+At\s+Agent\s+Till|Withdrawal\s+at\s+Agent(?:\s+Till)?|(?:Customer\s+)?Deposit\s+of\s+Funds\s+at\s+Agent\s+Till|Agent\s+Deposit\s+at|Customer\s+Bundle\s+Purchase\s+to|Airtime\s+Purchase(?:\s+with\s+Fuliza|\s+for)?|OD\s+Loan\s+Repayment\s+to|OverDraft\s+of\s+Credit\s+Party(?:\s+to)?)\s*[-:]?\s*/i,
      ""
    )
    .replace(/\s+to\s+Customer\s+via\s+API$/i, "")
    .replace(/\s+by\s*-\s*(?:\+?254|0)\d[\d*]+.*$/i, "")
    .trim();

  // Extract phone number or agent/till/paybill number
  let phoneOrAgent = "";
  let party = partyBlock;

  // Pattern A: "254712345678 - JOHN DOE" or "0712***345 JOHN DOE"
  const leadingPhoneMatch = partyBlock.match(
    /^(?<phone>(?:\+?254\d{9}|254\d{1,3}\*{3,6}\d{2,4}|0\d{9}|0\d{3}\*{3,5}\d{2,4}))\s*[-–]?\s*(?<party>.*)$/
  );
  // Pattern B: "400200 - COOPERATIVE BANK" or "4093441SAFARICOM DATA BUNDLES" (5-8 digit code)
  const leadingCodeMatch = partyBlock.match(
    /^(?<number>\d{5,8})(?:\s*[-–]\s*|\s*(?=[A-Z]))(?<party>.+)$/
  );
  // Pattern C: "JOHN DOE - 0712***345" or "JOHN DOE 0712345678"
  const trailingPhoneMatch = partyBlock.match(
    /^(?<party>.+?)\s*[-–]?\s+(?<phone>(?:\+?254\d{9}|254\d{1,3}\*{3,6}\d{2,4}|0\d{9}|0\d{3}\*{3,5}\d{2,4}))$/
  );

  if (leadingPhoneMatch) {
    phoneOrAgent = leadingPhoneMatch.groups.phone;
    party = leadingPhoneMatch.groups.party.replace(/^[-–.\s]+|[-–.\s]+$/g, "");
  } else if (leadingCodeMatch) {
    phoneOrAgent = leadingCodeMatch.groups.number;
    party = leadingCodeMatch.groups.party.replace(/^[-–.\s]+|[-–.\s]+$/g, "");
  } else if (trailingPhoneMatch) {
    phoneOrAgent = trailingPhoneMatch.groups.phone;
    party = trailingPhoneMatch.groups.party.replace(/^[-–.\s]+|[-–.\s]+$/g, "");
  }

  // Clean up wrapped hyphen artifacts like "M- PESA"
  party = normaliseWhitespace(party)
    .replace(/\bM-\s+PESA\b/g, "M-PESA")
    .replace(/^[-–.\s]+|[-–.\s]+$/g, "");

  if (!party) {
    if (transactionType === "Airtime Purchase") {
      party = "Safaricom Airtime";
    } else if (transactionType === "Transfer to ZIIDI" || transactionType === "Transfer from ZIIDI") {
      party = "ZIIDI";
    } else {
      party = clean;
    }
  }

  return {
    transactionType,
    direction,
    party,
    phoneOrAgent,
    reference,
    internalTransfer,
  };
}

/**
 * Parse extracted rows from an official Safaricom M-PESA PDF Statement.
 * Each input row has: { receiptNo, completionTime, details, status, paidIn, withdrawn, balance, rawLine }
 */
export function parseStatementRows(rows, metadata = {}) {
  const validRows = [];
  const unparsed = [];
  const nonCompleted = [];

  rows.forEach((row, index) => {
    const receiptNo = normaliseWhitespace(row.receiptNo).toUpperCase();
    const statusRaw = normaliseWhitespace(row.status);
    const details = normaliseWhitespace(row.details);
    const rawLine =
      row.rawLine ||
      [receiptNo, row.completionTime, details, statusRaw, row.paidIn, row.withdrawn, row.balance]
        .filter((v) => v != null && String(v).trim() !== "")
        .join(" | ");

    // Route failed / cancelled rows into nonCompleted
    if (/^(?:failed|cancelled|canceled|declined|expired)$/i.test(statusRaw)) {
      const normalizedStatus = /^fail|^declin|^expir/i.test(statusRaw) ? "Failed" : "Cancelled";
      nonCompleted.push({
        Status: normalizedStatus,
        "Raw Message": rawLine,
      });
      return;
    }

    const timestamp = parseStatementTimestamp(row.completionTime);
    if (!timestamp) {
      unparsed.push({
        Number: receiptNo || "UNKNOWN",
        Reason: `Could not parse completion time: "${row.completionTime || ""}"`,
        "Raw Message": rawLine,
      });
      return;
    }

    const paidIn = Math.abs(money(row.paidIn));
    const withdrawn = Math.abs(money(row.withdrawn));
    const hasBalance =
      row.balance != null &&
      String(row.balance).trim() !== "" &&
      String(row.balance).trim() !== "-";
    const balance = hasBalance ? money(row.balance) : null;

    validRows.push({
      receiptNo,
      timestamp,
      details,
      status: statusRaw || "Completed",
      paidIn,
      withdrawn,
      balance,
      rawLine,
      pdfIndex: index,
    });
  });

  // Detect if statement is ordered newest-first (standard Safaricom PDF order)
  let isDescending = false;
  if (validRows.length >= 2) {
    const firstTime = validRows[0].timestamp.getTime();
    const lastTime = validRows[validRows.length - 1].timestamp.getTime();
    if (firstTime > lastTime) {
      isDescending = true;
    }
  }

  // Group rows by Receipt No. so transaction charge rows fold into their parent transaction
  // (including 3-row Fuliza groups: OverDraft Inflow + Principal Outflow + Charge Outflow)
  const byReceipt = new Map();
  validRows.forEach((r) => {
    const key = r.receiptNo || `__ROW_${r.pdfIndex}`;
    if (!byReceipt.has(key)) byReceipt.set(key, []);
    byReceipt.get(key).push(r);
  });

  const records = [];
  const totalRows = validRows.length;

  for (const [, group] of byReceipt.entries()) {
    const chargeRows = [];
    const primaryRows = [];
    for (const r of group) {
      if (isChargeRow(r.details, r.paidIn, r.withdrawn)) {
        chargeRows.push(r);
      } else {
        primaryRows.push(r);
      }
    }

    // Track charges attached to specific primary rows
    const attachedCharges = new Map();
    const orphanCharges = [];

    for (const charge of chargeRows) {
      let target = null;
      // 1. Exact post-fee balance match: parent.balance - charge.withdrawn === charge.balance
      if (charge.balance != null) {
        target = primaryRows.find(
          (p) =>
            p.withdrawn > 0 &&
            p.balance != null &&
            Math.abs(p.balance - charge.withdrawn - charge.balance) < 0.025
        );
      }
      // 2. Fallback: unique outgoing primary row in this receipt group
      if (!target) {
        const outgoingPrimaries = primaryRows.filter((p) => p.withdrawn > 0);
        if (outgoingPrimaries.length === 1) {
          target = outgoingPrimaries[0];
        } else if (primaryRows.length === 1) {
          target = primaryRows[0];
        }
      }

      if (target) {
        if (!attachedCharges.has(target)) attachedCharges.set(target, []);
        attachedCharges.get(target).push(charge);
      } else {
        orphanCharges.push(charge);
      }
    }

    // Emit each primary row (with any folded charges)
    for (const parent of primaryRows) {
      const charges = attachedCharges.get(parent) || [];
      const totalFee = charges.reduce((sum, c) => sum + c.withdrawn, 0);

      let finalBalance = parent.balance;
      for (const c of charges) {
        if (
          c.balance != null &&
          finalBalance != null &&
          Math.abs(finalBalance - c.withdrawn - c.balance) < 0.025
        ) {
          finalBalance = c.balance;
        }
      }
      if (
        charges.length > 0 &&
        finalBalance === parent.balance &&
        parent.balance != null &&
        charges[0].balance != null &&
        charges[0].balance < parent.balance
      ) {
        finalBalance = charges[0].balance;
      }

      const combinedRaw =
        charges.length > 0
          ? [parent.rawLine, ...charges.map((c) => `[Charge] ${c.rawLine}`)].join(" || ")
          : parent.rawLine;

      const parsed = parseStatementDetails(parent.details, parent.paidIn, parent.withdrawn);
      const amount =
        parsed.direction === "In"
          ? parent.paidIn
          : parsed.direction === "Out"
            ? parent.withdrawn
            : 0.0;
      const chronoOrder = isDescending ? totalRows - parent.pdfIndex : parent.pdfIndex + 1;

      records.push(
        buildRecord({
          transactionId: parent.receiptNo,
          timestamp: parent.timestamp,
          transactionType: parsed.transactionType,
          direction: parsed.direction,
          amount,
          party: parsed.party,
          phoneOrAgent: parsed.phoneOrAgent,
          reference: parsed.reference,
          fee: totalFee,
          balanceAfter: finalBalance,
          internalTransfer: parsed.internalTransfer,
          rawMessage: combinedRaw,
          sourceOrder: chronoOrder,
        })
      );
    }

    // Emit any genuinely orphaned charge rows so balance reconciliation still stays exact
    for (const item of orphanCharges) {
      const chronoOrder = isDescending ? totalRows - item.pdfIndex : item.pdfIndex + 1;
      records.push(
        buildRecord({
          transactionId: item.receiptNo,
          timestamp: item.timestamp,
          transactionType: "Transaction Charge",
          direction: "Out",
          amount: 0.0,
          party: "Safaricom M-PESA",
          phoneOrAgent: "",
          reference: "",
          fee: item.withdrawn,
          balanceAfter: item.balance,
          internalTransfer: false,
          rawMessage: item.rawLine,
          sourceOrder: chronoOrder,
        })
      );
    }
  }

  records.sort(compareRecordsChronologically);

  return {
    sourceFormat: "pdf_statement",
    metadata,
    activity: records,
    unparsed,
    nonCompleted,
  };
}

function compareRecordsChronologically(a, b) {
  const diff = a._Timestamp.getTime() - b._Timestamp.getTime();
  if (diff !== 0) return diff;
  return a._SourceOrder - b._SourceOrder;
}

/**
 * Fallback line parser for plain text that contains tabular Safaricom statement lines.
 */
export function parseStatementTextFallback(text) {
  const lines = String(text).split(/\r?\n/);
  const rows = [];
  const rowStartPattern =
    /^(?<receipt>(?=[A-Z0-9]{9,12}\b)(?=.*\d)(?=.*[A-Z])[A-Z0-9]{9,12})\s+(?<datetime>\d{4}[-/]\d{1,2}[-/]\d{1,2}\s+\d{1,2}:\d{2}(?::\d{2})?|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)\s+(?<rest>.+)$/i;

  let current = null;

  const flushCurrent = () => {
    if (!current) return;
    // Try to pull trailing Status + Paid In / Withdrawn / Balance from combined rest
    const rest = normaliseWhitespace(current.rest);
    const tailMatch = rest.match(
      /^(?<details>.+?)\s+(?<status>Completed|Failed|Cancelled|Canceled|Reversed)\s+(?<nums>[-,\d.\s]+)$/i
    );
    if (tailMatch) {
      const nums = tailMatch.groups.nums
        .trim()
        .split(/\s+/)
        .filter((tok) => /^-?[\d,]+(?:\.\d{2})?$/.test(tok));
      let paidIn = "";
      let withdrawn = "";
      let balance = "";

      if (nums.length >= 3) {
        paidIn = nums[nums.length - 3];
        withdrawn = nums[nums.length - 2];
        balance = nums[nums.length - 1];
      } else if (nums.length === 2) {
        // One of Paid In / Withdrawn was empty; sign or wording disambiguates
        const firstVal = money(nums[0]);
        balance = nums[1];
        if (firstVal < 0) {
          withdrawn = nums[0];
        } else if (
          /\b(?:received|deposit|cash\s+in|from\s+ziidi|salary|business\s+payment\s+from|b2c)\b/i.test(
            tailMatch.groups.details
          )
        ) {
          paidIn = nums[0];
        } else {
          withdrawn = nums[0];
        }
      } else if (nums.length === 1) {
        balance = nums[0];
      }

      rows.push({
        receiptNo: current.receiptNo,
        completionTime: current.completionTime,
        details: tailMatch.groups.details,
        status: tailMatch.groups.status,
        paidIn,
        withdrawn,
        balance,
        rawLine: `${current.receiptNo} ${current.completionTime} ${rest}`,
      });
    } else {
      rows.push({
        receiptNo: current.receiptNo,
        completionTime: current.completionTime,
        details: rest,
        status: "Completed",
        paidIn: "",
        withdrawn: "",
        balance: "",
        rawLine: `${current.receiptNo} ${current.completionTime} ${rest}`,
      });
    }
    current = null;
  };

  for (const rawLine of lines) {
    const line = normaliseWhitespace(rawLine);
    if (!line) continue;
    if (/^(?:Page\s+\d+\s+of\s+\d+|Receipt\s+No\.?|Disclaimer|DETAILED\s+STATEMENT)/i.test(line)) {
      continue;
    }
    const startMatch = line.match(rowStartPattern);
    if (startMatch) {
      flushCurrent();
      current = {
        receiptNo: startMatch.groups.receipt.toUpperCase(),
        completionTime: startMatch.groups.datetime,
        rest: startMatch.groups.rest,
      };
    } else if (current) {
      current.rest += " " + line;
    }
  }
  flushCurrent();

  return rows;
}

/**
 * Auto-detect and parse plain text input (SMS export or statement text).
 */
export function parseAnyText(text) {
  const smsResult = parseSmsTransactions(text);
  if (
    smsResult.activity.length > 0 ||
    smsResult.unparsed.length > 0 ||
    smsResult.nonCompleted.length > 0
  ) {
    return smsResult;
  }

  const fallbackRows = parseStatementTextFallback(text);
  if (fallbackRows.length > 0) {
    return parseStatementRows(fallbackRows);
  }

  return smsResult;
}

/**
 * Create overall, transaction-type, and daily cash-flow summaries
 * (exact parity with create_summary in mpesa_parser.py).
 */
export function createSummary(activity) {
  const financial = activity
    .filter((r) => r.Direction === "In" || r.Direction === "Out")
    .slice()
    .sort(compareRecordsChronologically);

  const external = financial.filter((r) => r["Internal Transfer"] === "No");
  const internal = financial.filter((r) => r["Internal Transfer"] === "Yes");

  const sum = (arr, field) => round2(arr.reduce((acc, row) => acc + (Number(row[field]) || 0), 0));

  let overall;
  if (financial.length === 0) {
    overall = [
      { Metric: "Confirmed activity records", Value: activity.length, type: "integer" },
      { Metric: "Completed money movements", Value: 0, type: "integer" },
      { Metric: "Total money into M-PESA", Value: 0.0, type: "currency" },
      { Metric: "Total money out (before fees)", Value: 0.0, type: "currency" },
      { Metric: "Transaction charges", Value: 0.0, type: "currency" },
      { Metric: "Total deducted from M-PESA", Value: 0.0, type: "currency" },
      { Metric: "Net M-PESA movement", Value: 0.0, type: "currency" },
    ];
  } else {
    const firstRow = financial[0];
    const lastRow = financial[financial.length - 1];
    const openingBalance =
      firstRow["Balance After"] != null
        ? round2(firstRow["Balance After"] - firstRow["Net M-PESA Change"])
        : null;
    const closingBalance = lastRow["Balance After"] != null ? round2(lastRow["Balance After"]) : null;
    const netMovement = sum(financial, "Net M-PESA Change");
    const calculatedClosing =
      openingBalance != null ? round2(openingBalance + netMovement) : null;
    let reconciliationDifference =
      closingBalance != null && calculatedClosing != null
        ? round2(closingBalance - calculatedClosing)
        : null;
    if (reconciliationDifference != null && Math.abs(reconciliationDifference) < 0.005) {
      reconciliationDifference = 0.0;
    }

    overall = [
      { Metric: "Period start", Value: firstRow._Timestamp, type: "datetime" },
      { Metric: "Period end", Value: lastRow._Timestamp, type: "datetime" },
      { Metric: "Confirmed activity records", Value: activity.length, type: "integer" },
      { Metric: "Completed money movements", Value: financial.length, type: "integer" },
      { Metric: "External money received/deposited", Value: sum(external, "Money In"), type: "currency" },
      { Metric: "Money moved from ZIIDI to M-PESA", Value: sum(internal, "Money In"), type: "currency" },
      { Metric: "Total money into M-PESA", Value: sum(financial, "Money In"), type: "currency" },
      { Metric: "External payments/withdrawals", Value: sum(external, "Money Out"), type: "currency" },
      { Metric: "Money moved from M-PESA to ZIIDI", Value: sum(internal, "Money Out"), type: "currency" },
      { Metric: "Total money out (before fees)", Value: sum(financial, "Money Out"), type: "currency" },
      { Metric: "Transaction charges", Value: sum(financial, "Transaction Cost"), type: "currency" },
      { Metric: "Total deducted from M-PESA", Value: sum(financial, "Total Debit"), type: "currency" },
      { Metric: "Net M-PESA movement", Value: netMovement, type: "currency" },
      { Metric: "Estimated opening balance", Value: openingBalance, type: "currency" },
      { Metric: "Latest recorded balance", Value: closingBalance, type: "currency" },
      { Metric: "Balance reconciliation difference", Value: reconciliationDifference, type: "currency" },
    ];
  }

  // Breakdown by transaction type (sorted alphabetically like pandas groupby sort=True)
  const typeMap = new Map();
  for (const row of financial) {
    const key = row["Transaction Type"];
    if (!typeMap.has(key)) {
      typeMap.set(key, {
        "Transaction Type": key,
        Count: 0,
        Amount: 0,
        Fees: 0,
        "Money In": 0,
        "Money Out": 0,
        "Total Debit": 0,
        "Net Change": 0,
      });
    }
    const bucket = typeMap.get(key);
    bucket.Count += 1;
    bucket.Amount = round2(bucket.Amount + row.Amount);
    bucket.Fees = round2(bucket.Fees + row["Transaction Cost"]);
    bucket["Money In"] = round2(bucket["Money In"] + row["Money In"]);
    bucket["Money Out"] = round2(bucket["Money Out"] + row["Money Out"]);
    bucket["Total Debit"] = round2(bucket["Total Debit"] + row["Total Debit"]);
    bucket["Net Change"] = round2(bucket["Net Change"] + row["Net M-PESA Change"]);
  }
  const byType = Array.from(typeMap.values()).sort((a, b) =>
    a["Transaction Type"].localeCompare(b["Transaction Type"])
  );

  // Daily cash flow (sorted by date ascending)
  const dailyMap = new Map();
  for (const row of financial) {
    const ts = row._Timestamp;
    const dateKey = `${ts.getFullYear()}-${String(ts.getMonth() + 1).padStart(2, "0")}-${String(ts.getDate()).padStart(2, "0")}`;
    if (!dailyMap.has(dateKey)) {
      dailyMap.set(dateKey, {
        Date: new Date(ts.getFullYear(), ts.getMonth(), ts.getDate(), 0, 0, 0, 0),
        _key: dateKey,
        "Money In": 0,
        "Money Out": 0,
        Fees: 0,
        "Net Change": 0,
      });
    }
    const bucket = dailyMap.get(dateKey);
    bucket["Money In"] = round2(bucket["Money In"] + row["Money In"]);
    bucket["Money Out"] = round2(bucket["Money Out"] + row["Money Out"]);
    bucket.Fees = round2(bucket.Fees + row["Transaction Cost"]);
    bucket["Net Change"] = round2(bucket["Net Change"] + row["Net M-PESA Change"]);
  }
  const daily = Array.from(dailyMap.values())
    .sort((a, b) => a._key.localeCompare(b._key))
    .map(({ _key, ...rest }) => rest);

  return { overall, byType, daily };
}

/**
 * Return a timestamped filename matching mpesa_parser.py, e.g. 4Nov26_18-19-05_Mpesa_full_picture.xlsx
 */
export function buildOutputFilename(now = new Date()) {
  const day = now.getDate();
  const mon = SHORT_MONTHS[now.getMonth()];
  const yy = String(now.getFullYear()).slice(-2);
  const hh = String(now.getHours()).padStart(2, "0");
  const mm = String(now.getMinutes()).padStart(2, "0");
  const ss = String(now.getSeconds()).padStart(2, "0");
  return `${day}${mon}${yy}_${hh}-${mm}-${ss}_Mpesa_full_picture.xlsx`;
}
