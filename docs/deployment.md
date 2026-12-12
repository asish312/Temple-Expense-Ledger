# Private deployment and data contract

## Step 1 — Prepare a staging copy

Make a copy of the existing workbook. Do not alter production records or the existing form responses sheet. The source assumes `Expense Entry` has data beginning at row 6, in columns A:H:

| Column | Meaning |
|---|---|
| A | Serial number |
| B | Expense date |
| C | Vendor / particulars |
| D | Category |
| E | Cash paid |
| F | Bank / UPI paid |
| G | Total (formula E+F) |
| H | Remarks |

Verify these against the actual workbook before deploying. Form-response mapping is header-based. An optional Import Status column is created only when an operator imports or skips a bill. No new ledger columns are required.

## Step 2 — Configure Apps Script

Create a separate Apps Script project with Code.gs and Index.html. Set Project Settings → Script Properties:

| Property | Example / default |
|---|---|
| SPREADSHEET_ID | Your staging workbook ID; never commit this |
| SHEET_ENTRIES | Expense Entry |
| DATA_START_ROW | 6 |
| SHEET_FORM_RESPONSES | Form Responses |
| IMPORT_STATUS_HEADER | Import Status |
| CATEGORIES | Comma-separated approved category labels; defaults in Code.gs |
| ALLOW_LIVE_TESTS | Omit or false outside disposable staging |

Verify category labels and the workbook/project time zones (e.g. Asia/Kolkata).

## Step 3 — Validate

Run `npm test` locally for non-mutating tests. On a disposable copy only, add Test.gs, set ALLOW_LIVE_TESTS=true and run runAllTests() in the Apps Script editor. These integration tests exercise writes, imports, deletion and PDF generation; they may alter the workbook even though cleanup is attempted. Never run them against production. Remove ALLOW_LIVE_TESTS and omit Test.gs from production.

## Step 4 — Free private web app

Deploy → New deployment → Web app. Execute as Me, access Only myself for initial owner-only use. Never select public/anonymous access. For additional operators, review authorization and workbook permissions first; prefer execution as the accessing user with appropriate access controls. Open the authorized URL on phone or desktop; no app-store purchase or installation is required. Google Apps Script and Sheets quotas apply. GitHub Pages serves only the fictional demonstration.

## Safety and recovery

- Edit and delete require a snapshot revision. Changed or moved rows are rejected. This is optimistic conflict detection, not a durable row ID or database transaction; direct spreadsheet edits and independent scripts are not covered by ScriptLock.
- A pending bill must match the reviewed revision and be eligible. Import writes Importing before posting, then Imported. An interruption leaves a blocked record for manual reconciliation. Check both ledger and response before marking Imported (if posted) or clearing status (only after proving no post). Do not blindly retry. Cross-sheet operations are not atomic.
- Formula-like input is escaped; dates, amounts and approved categories are validated.
- Historical stored totals are compared to cash + bank; discrepancies and unknown dates are surfaced without changing existing cells. Historical amount parsing needs staging verification.
- A failed manual add may have written a row before refresh failed; verify the ledger before retrying. Durable manual-create idempotency and permanent audit trail are future work.
- Form mapping is inferred; missing payment mode, category or date requires operator confirmation. Validate real headers before deployment.
- Public preview is fictional by construction, not by masking real data. The adapter rejects all server actions except reading the demo snapshot.

## Acceptance

Six offline Node tests passed in the prepared package. The local synthetic demo was checked with Chromium at 390 × 844 and 1440 × 900. Actual Apps Script execution, workbook layout, PDF generation, device-specific Safari and public deployment remain separate acceptance steps.
