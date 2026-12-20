# Google Sheets + Apps Script Starter (`excel-agent-skills` v1.6)

A production-ready **V8 Google Apps Script** counterpart to our Excel `.xlsm` wholesale cash-control architecture — enforcing **`LockService`**, **blind shift counting**, **bank-transfer separation**, **static timestamps**, **period locking**, **Drive PDF export**, **idempotent daily email digests**, and **fail-closed `doPost` webhook security**.

## Quick Setup (3 Minutes)
1. Create a blank **Google Sheet** → **`Extensions > Apps Script`**.
2. Paste [`Code.gs`](Code.gs) into the Apps Script editor → **Save**.
3. Open **Project Settings > Script Properties** and add:
   - `ARCHIVE_FOLDER_ID` — target Google Drive folder ID for shift PDF exports.
   - `ALERT_RECIPIENT_EMAIL` — owner/manager digest recipient email.
   - `WEBHOOK_TOKEN` — long random token (required for `doPost` JSON API; endpoint fails closed if unset!).
4. Reload the Google Sheet → click **`Cash Control > 1. Setup Starter Sheets (RTL)`** (creates 9 color-coded normalized tabs with `Dr=Cr` check!).
5. Optional: Add a daily **Time-driven Trigger** on `sendDailyAlertDigest` (`08:00 AM`).

## 2026 Quota & Safety Notes
- **Cell budget:** `20,000,000` cells per Google Sheets workbook (archive raw logs `>200K` rows to BigQuery / **Connected Sheets**).
- **Apps Script:** `6 min` max runtime / `30s` custom function / `90 min` (Gmail) or `6 hrs` (Workspace) daily triggers / `300 rpm` Sheets API.
- **Zero hardcoded secrets:** Never place API keys, passwords, or webhook tokens inside sheet cells or `.gs` files.
- Inspired by verified open-source patterns cited in [`docs/research/excel-gsheets-studies-and-oss-projects.md`](../../docs/research/excel-gsheets-studies-and-oss-projects.md).
