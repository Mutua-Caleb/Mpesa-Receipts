# M-PESA Receipts — PDF & SMS to Excel Cash-Flow Converter

A free, privacy-first web app (hosted on **GitHub Pages**) that unlocks password-protected **Safaricom M-PESA PDF statements** and **M-PESA SMS exports** directly in your browser and exports a formatted multi-sheet Excel (`.xlsx`) cash-flow workbook.

**Live UI:** `https://mutua-caleb.github.io/Mpesa-Receipts/`

## Key Features

- **100% Client-Side & Private:** Your PDF statement and password are decrypted strictly inside your browser using Mozilla PDF.js — nothing is ever uploaded to a server.
- **Password-Protected PDF Support:** Prompts for your M-PESA statement password (National ID or 6-digit Safaricom code) with instant retry if mistyped.
- **Dual Format Support:**
  - Official **Safaricom M-PESA PDF Statements** (coordinate-aware table parsing, multi-line details joining, automatic transaction charge row pairing, and statement metadata extraction).
  - **M-PESA SMS Exports** (`.pdf`, `.txt`, or pasted directly), matching `mpesa_parser.py` 1:1.
- **Formatted 4-Sheet Excel Workbook (`.xlsx`):**
  - `Transactions` — 21 structured ledger columns (`Date Paid`, `Time`, `Payee`, `Transaction Type`, `Phone / Agent Number`, `Reference`, `Transaction Cost`, `Money In`, `Money Out`, `Total Debit`, `Net M-PESA Change`, `Balance After`, `Internal Transfer`, hidden `Raw Message`, conditional formatting, Ksh currency formatting).
  - `Summary` — Overall position with balance reconciliation, Breakdown by transaction type, Daily cash flow, and an embedded *Money In vs Money Out* chart.
  - `Unparsed Confirmed` — Any confirmed records requiring review.
  - `Failed or Cancelled` — Non-completed attempts kept separate from cash flow.
- **Python CLI Included:** The original Python SMS parser is preserved in [`mpesa_parser.py`](./mpesa_parser.py).

## Running Locally

Because the web app uses ES modules and a PDF.js web worker, serve the folder over any static HTTP server:

```bash
python3 -m http.server 8080
```

Then open `http://localhost:8080`.

### Python CLI Usage

```bash
python3 mpesa_parser.py --input mpesa_log.txt
```

## Project Structure

- `index.html`, `css/styles.css`, `js/app.js` — Static GitHub Pages web interface
- `js/pdf-extractor.js` — Client-side PDF decryption and coordinate-aware table/text extraction
- `js/parser.js` — M-PESA SMS & Safaricom PDF statement parser + summary engine
- `js/excel-exporter.js` — Formatted 4-sheet `.xlsx` & `.csv` exporter
- `vendor/` — Self-hosted minified browser bundles for `pdfjs-dist` and `exceljs`
- `mpesa_parser.py` — Original Python CLI script
