# Google Apps Script Automation, HTML Sidebars, PDF/Gmail & `n8n` Webhook Bridge

Production-grade JavaScript automation patterns distilled from **440 Apps Script videos** in the catalog — zero hardcoded secrets, batch array I/O, `LockService` concurrency safety, Arabic RTL support, and clean webhook integration with **`n8n`**.

---

## 1. Golden Performance & Safety Rules

1. **Batch I/O only:** Read `sheet.getRange(...).getValues()` **once** into memory, process in JS arrays, write `setValues()` **once**. Looping `getValue()`/`setValue()` on 500 rows can hit Apps Script's **6-minute execution limit**!
2. **Concurrency guard:** Wrap record appends / sequential ID generation in `LockService.getScriptLock()` (`tryLock(10000)` + `finally { lock.releaseLock(); }`) so two simultaneous form/webhook submissions never overwrite the same row.
3. **Secrets hygiene:** Store API keys, `n8n` webhook URLs, and bearer tokens in **Project Settings → Script Properties** (`PropertiesService.getScriptProperties().getProperty('N8N_WEBHOOK_URL')`), **never** in cells or HTML templates!
4. **Simple vs Installable Triggers:**
   - Simple `onOpen(e)` / `onEdit(e)`: zero authorization prompt, **CANNOT** send emails (`MailApp`), call `UrlFetchApp`, or access another spreadsheet.
   - **Installable Triggers** (Triggers clock icon → Add Trigger): required for `UrlFetchApp`, `MailApp`/`GmailApp`, Drive PDF export, and time-driven schedules.

---

## 2. Custom Menu, RTL Sheet Helper & Safe `onEdit` Timestamp

```javascript
/**
 * Builds custom App Menu on spreadsheet open.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Company App')
    .addItem('Open Data Entry Sidebar (AR/EN)', 'showEntrySidebar')
    .addItem('Export Active Sheet to PDF & Email', 'emailActiveSheetPdf')
    .addSeparator()
    .addItem('Sync Pending Rows to n8n', 'syncPendingToN8n')
    .addItem('Toggle RTL on Active Tab', 'toggleRtlActiveSheet')
    .addToUi();
}

/**
 * Toggles Right-to-Left layout for Arabic/Hebrew tabs.
 */
function toggleRtlActiveSheet() {
  const sheet = SpreadsheetApp.getActiveSheet();
  sheet.setRightToLeft(!sheet.isSheetHidden() && !sheet.isRightToLeft());
}

/**
 * Simple onEdit trigger: stamps UpdatedAt (col G = 7) when Status (col F = 6) changes.
 * Ignores edits outside the 'Orders' sheet or header row.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== 'Orders') return;
  const row = e.range.getRow();
  if (row < 2 || e.range.getColumn() !== 6) return;

  sheet.getRange(row, 7).setValue(new Date()); // ISO formatted via column number format
}
```

---

## 3. Fast Batch Processing + `LockService` Record Append

```javascript
/**
 * Appends a validated order row safely under ScriptLock.
 * Called from HTML Sidebar (google.script.run) or n8n/Web App.
 */
function appendOrderRecord(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('Sheet is busy. Please retry in a moment.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Orders') || ss.insertSheet('Orders');
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(['OrderID', 'DateISO', 'Customer', 'SKU', 'Qty', 'Status', 'UpdatedAt']);
    }
    const nextNum = sheet.getLastRow(); // header is row 1 -> first order = 1
    const orderId = 'ORD-' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd') +
                    '-' + String(nextNum).padStart(4, '0');
    const qty = Number(payload.qty);
    if (!payload.customer || !payload.sku || !Number.isFinite(qty) || qty <= 0) {
      throw new Error('Invalid customer, SKU, or quantity.');
    }
    sheet.appendRow([orderId, new Date(), String(payload.customer).trim(),
                     String(payload.sku).trim(), qty, 'New', new Date()]);
    return { ok: true, orderId };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Bulk status recalculation (1 read + 1 write = ~50x faster than cell loops).
 */
function recalcReorderFlags() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventory');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  // Read A2:F (SKU, Name, OnHand, Reserved, Reorder, Status)
  const range = sheet.getRange(2, 1, lastRow - 1, 6);
  const rows = range.getValues();
  const statusOut = rows.map(r => {
    const available = Number(r[2] || 0) - Number(r[3] || 0);
    const reorder = Number(r[4] || 0);
    return [available <= 0 ? 'OUT_OF_STOCK' : (available <= reorder ? 'REORDER' : 'OK')];
  });
  sheet.getRange(2, 6, statusOut.length, 1).setValues(statusOut);
}
```

---

## 4. HTML Sidebar Form (Supports Arabic RTL + English LTR)

Save as `Sidebar.html` alongside `Code.gs`:

```javascript
// In Code.gs
function showEntrySidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Order Entry — إدخال طلب')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}
```

```html
<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
  <base target="_top">
  <style>
    body { font-family: 'Segoe UI', Tahoma, sans-serif; padding: 14px; background: #F8FAFC; color: #0F172A; }
    label { display: block; font-size: 12px; font-weight: 600; margin-top: 10px; }
    input { width: 100%; box-sizing: border-box; padding: 8px; border: 1px solid #CBD5E1; border-radius: 6px; margin-top: 4px; }
    button { margin-top: 14px; width: 100%; padding: 10px; border: 0; border-radius: 6px; background: #185C37; color: #FFF; font-weight: 600; cursor: pointer; }
    button:disabled { opacity: 0.6; }
    #msg { margin-top: 10px; font-size: 12px; }
  </style>
</head>
<body>
  <h3>إدخال طلب جديد</h3>
  <label>العميل (Customer)</label><input id="customer" required />
  <label>رمز الصنف (SKU)</label><input id="sku" required />
  <label>الكمية (Qty)</label><input id="qty" type="number" min="1" value="1" required />
  <button id="btn" onclick="submitOrder()">حفظ الطلب</button>
  <div id="msg"></div>
  <script>
    function submitOrder() {
      const btn = document.getElementById('btn');
      const msg = document.getElementById('msg');
      btn.disabled = true; msg.textContent = 'Saving...';
      const payload = {
        customer: document.getElementById('customer').value,
        sku: document.getElementById('sku').value,
        qty: document.getElementById('qty').value
      };
      google.script.run
        .withSuccessHandler(res => {
          msg.style.color = '#166534';
          msg.textContent = 'Saved: ' + res.orderId;
          btn.disabled = false;
        })
        .withFailureHandler(err => {
          msg.style.color = '#991B1B';
          msg.textContent = 'Error: ' + err.message;
          btn.disabled = false;
        })
        .appendOrderRecord(payload);
    }
  </script>
</body>
</html>
```

*(Never build HTML by concatenating untrusted spreadsheet strings without escaping — prevents XSS inside the modal/sidebar!)*

---

## 5. Automated PDF Export & Gmail Dispatch (Single Sheet, A4 Ready)

```javascript
/**
 * Exports ONLY the active sheet as a clean A4 Portrait PDF and emails it.
 * Requires an installable trigger or manual menu click (uses GmailApp + UrlFetchApp).
 */
function emailActiveSheetPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const recipient = PropertiesService.getScriptProperties().getProperty('REPORT_EMAIL');
  if (!recipient) throw new Error('Set Script Property REPORT_EMAIL first.');

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export'
    + '?format=pdf&size=a4&portrait=true&fitw=true'
    + '&sheetnames=false&printtitle=false&pagenumbers=true&gridlines=false&fzr=false'
    + '&gid=' + sheet.getSheetId();

  const resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error('PDF export failed: HTTP ' + resp.getResponseCode());
  }
  const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const pdf = resp.getBlob().setName(sheet.getName() + '_' + stamp + '.pdf');

  GmailApp.sendEmail(recipient, 'Daily Report: ' + sheet.getName() + ' (' + stamp + ')',
    'Attached is the latest A4 PDF report exported from Google Sheets.',
    { attachments: [pdf] });
}
```
*Note:* Make sure Drive/OAuth scope allows `spreadsheets.readonly` + `script.external_request` (auto-detected on first save & authorize).

---

## 6. Two-Way `n8n` Webhook Bridge (Sheets ↔ n8n / Gmail / WhatsApp / Telegram)

### 6.1 Outbound: Google Sheets → `n8n` Webhook (Installable Trigger)
```javascript
/**
 * Sends rows where SyncStatus (col H = 8) is 'PENDING' to an n8n Webhook URL
 * stored in Script Properties (N8N_WEBHOOK_URL + N8N_API_KEY).
 */
function syncPendingToN8n() {
  const props = PropertiesService.getScriptProperties();
  const webhookUrl = props.getProperty('N8N_WEBHOOK_URL');
  const apiKey = props.getProperty('N8N_API_KEY');
  if (!webhookUrl) throw new Error('Missing N8N_WEBHOOK_URL Script Property.');

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const values = sheet.getRange(2, 1, lastRow - 1, 8).getValues();

  const updates = values.map(row => [row[7]]);
  let sent = 0;
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][7]).toUpperCase() !== 'PENDING') continue;
    const body = {
      orderId: values[i][0], date: values[i][1], customer: values[i][2],
      sku: values[i][3], qty: values[i][4], status: values[i][5]
    };
    const res = UrlFetchApp.fetch(webhookUrl, {
      method: 'post',
      contentType: 'application/json; charset=utf-8',
      headers: apiKey ? { 'X-API-Key': apiKey } : {},
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    if (code >= 200 && code < 300) {
      updates[i][0] = 'SYNCED';
      sent++;
    } else {
      updates[i][0] = 'ERR_' + code;
    }
  }
  sheet.getRange(2, 8, updates.length, 1).setValues(updates);
  Logger.log('Synced rows: ' + sent);
}
```

### 6.2 Inbound: `n8n` / External App → Google Sheets Web App (`doPost`)
Deploy via **Deploy → New deployment → Web app** (`Execute as: Me`, validate a shared secret inside payload/query param because Apps Script `doPost` strips custom HTTP Authorization headers!):
```javascript
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const expected = PropertiesService.getScriptProperties().getProperty('INBOUND_SECRET');
    if (!expected || data.secret !== expected) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'unauthorized' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const result = appendOrderRecord(data);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
```

---

## 7. Automation Engine Comparison: Apps Script vs VBA vs Office Scripts

| Dimension | Google Apps Script | Excel VBA (`.xlsm`) | Excel Office Scripts (`.xlsx`) |
| :--- | :--- | :--- | :--- |
| Language | JavaScript (V8) | Visual Basic for Applications | TypeScript |
| Runtime | Google Cloud | Windows / Mac Desktop only | Browser / Web / Desktop / Power Automate |
| Max Execution | `6 min` / call (consumer/WS) | Unlimited (local CPU) | `~120 sec` Cloud / Flow timeout |
| Triggers & Webhooks | Native time, `onEdit`, `doGet/doPost`, Gmail | Events (`Workbook_Open`, `Worksheet_Change`) | Power Automate scheduled/webhook flows |
| Offline Access | Limited / No | **100% Offline** | Requires M365 Cloud |
| Security Hygiene | OAuth scopes + Script Properties | Trusted Locations + Unblock | Tenant admin + modern sandboxing |
| Best Use Case | Collaborative SMB apps, Forms, Gmail, `n8n`, Web Apps | Heavy desktop POS/ERP/UserForm apps, local COM/PDF | Zero-macro corporate SharePoint reporting |

*(Key Quotas reminder: ~100 Gmail sends/day consumer / 1,500 Workspace; 20,000 `UrlFetch` calls/day consumer / 100,000 Workspace; 90 min/day trigger runtime consumer. Check live Google Quotas page for current tier limits.)*

---

## 8. Grounded Video Sources
- *Paul O'Malley* — [Google Apps Script for Beginners: Automate Google Sheets](https://www.youtube.com/watch?v=NI7kKWzwcHc)
- *Analytics with Adam* — [Google Apps Script for Beginners: Start Automating Google Sheets](https://www.youtube.com/watch?v=8UmdqwY9AdA) (414K views)
- *Vedakarna* — [Automated Data Entry Form & Dashboard Using Google Sheets + Apps Script](https://www.youtube.com/watch?v=qrBbSacu0_M)
- *DNhanlab* — [How to Deploy a Web App on Google Sheets using Apps Script](https://www.youtube.com/watch?v=FacbiEAyXZI)
- *TechLever* — [Free Inventory Management with Dashboard using Google Sheet and Apps Script](https://www.youtube.com/watch?v=M99rXHvuyEU)
- *Mazen Analytics* — [ازاي تعمل سيستم كامل للبزنس بأستخدام Google app script و ال Ai](https://www.youtube.com/watch?v=8YYYzgKEQgU)
- *Kariim Nabiil - كريم نبيل* — [002 n8n with Karim: إزاي توصل جوجل شيتس بالجيميل](https://www.youtube.com/watch?v=HdU_jOthCDc) (139K views)
- *Mohammad Rameez Imdad* — [n8n + Google Sheets + Gmail Alerts](https://www.youtube.com/watch?v=YqorbcCGAqE) · [n8n WhatsApp Automation to Google Sheets](https://www.youtube.com/watch?v=8SYF5xXNC6U) · [CRUD Web Dashboard: Google Sheets + Apps Script + React](https://www.youtube.com/watch?v=nD0IyJLKio4)

---

## 7. Official 2026 Google Sheets & Apps Script Quotas, Concurrency & Open-Source Blueprints (`v1.6`)

*See full synthesis in [`docs/research/excel-gsheets-studies-and-oss-projects.md`](../../../docs/research/excel-gsheets-studies-and-oss-projects.md).*

### 7.1 Exact Capacity & Quota Table (Avoid Silent Timeouts & `429` Crashes!)
| Limit / Quota | Consumer (`@gmail.com`) | Google Workspace | Engineering Defense |
| :--- | :--- | :--- | :--- |
| **Workbook Cell Ceiling (`2026`)** | **`20,000,000` cells** *(doubled from 10M!)* | **`20,000,000` cells** | Prune empty trailing rows/cols; move raw logs `>200K` rows to **Connected Sheets (BigQuery)** |
| **Max Columns / File Size** | `18,278` cols (`ZZZ`) · `~100 MB` | Same | Normalize into relational tabs |
| **`IMPORTRANGE` / `IMPORT*`** | **`10 MB`/req** · `50` `IMPORT*` | Same | Consolidate via Apps Script batch sync instead of chaining `IMPORTRANGE`! |
| **Script Runtime / Custom Fn** | **`6 min`** / **`30 sec`** | `6 min` / `30 sec` | Chunk loops + save cursor in `PropertiesService` + schedule continuation trigger |
| **Daily Trigger Runtime** | `90 min/day` | `6 hrs/day` | Never poll every 1 min unnecessarily |
| **`UrlFetchApp` / `MailApp`** | `20K` / `100` recips/day | `100K` / `1,500`/day | Queue & deduplicate alerts |
| **`PropertiesService` / `CacheService`** | `500 KB` (`9 KB/val`) / `100 KB/key` (`6h` TTL) | Same | Store API keys **only** in `ScriptProperties`, never in cells! |
| **Sheets API Rate Limit** | **`300 rpm/project`** (`60 rpm/user`) | Same | Batch `getValues()`/`setValues()` + **exponential backoff on HTTP `429`**! |

### 7.2 Production `LockService` + Batch Write Guard (Prevents Race Conditions!)
Whenever multiple users or a Web App (`doPost`) write concurrently to the same Sheet:
```javascript
function appendRowSafely(sheetName, rowValues) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('Sheet busy — please retry in a moment.');
  }
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
    sh.appendRow([new Date(), ...rowValues]); // Static timestamp (never =TODAY()!)
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
```
### 7.3 Verified Open-Source Google Sheets + Apps Script Reference Architectures
- **[`rameezscripts/wholesale-distribution-management-system-google-sheets-apps-script`](https://github.com/rameezscripts/wholesale-distribution-management-system-google-sheets-apps-script):** 21-module ERP (FIFO batches, POs, commissions, P&L, RBAC, React/DataTables Web App).
- **[`wannabeweb3guy/solid-inventory-management-system`](https://github.com/wannabeweb3guy/solid-inventory-management-system):** Small-biz inventory using **static date stamping** (prevents `=TODAY()` corruption!) + smart row detection.
- **[`samuelgursky/invoicing`](https://github.com/samuelgursky/invoicing):** Sheet row → Google Docs template → auto-versioned Drive PDF invoicing.
- **[`touhidulislam1999/Order-Management-and-Invoice-System-Using-Google-Apps-Script`](https://github.com/touhidulislam1999/Order-Management-and-Invoice-System-Using-Google-Apps-Script):** Forms → Sheets → Drive invoices.
- **[`Brmanzo/Google-Sheets-Accounting-Tools`](https://github.com/Brmanzo/Google-Sheets-Accounting-Tools):** Modular Apps Script ledger/accounting helpers.
