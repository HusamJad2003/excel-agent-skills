# Office Scripts (TypeScript `Automate` Tab) & Excel Table Pipelines

Modern **zero-macro cloud automation** powered by **TypeScript (`ExcelScript`)** inside Excel for the Web, Teams, and Microsoft 365 Enterprise Desktop — **zero `.xlsm` security warnings, zero VBA blocked-file errors**.

---

## 1. Prerequisites & Action Recorder Quick Start

Preserved 100% from prior craft (*Automate Reports in Excel using Office Scripts - Time Saving Tip to Auto Format Reports* — Sharon Smith, `3-presentation-and-data-skills.md`).

### Availability Check
- Requires **Microsoft 365 Business/Enterprise** license with Office Scripts enabled by IT admin (`Microsoft 365 Admin Center > Settings > Org settings > Office Scripts`).
- **Skip Office Scripts** if IT has disabled the **`Automate`** tab or users rely exclusively on standalone Office 2019/2021 perpetual licenses.

### Recording Repeatable Formatting (`Automate > Record Actions`)
1. Open **Excel for the Web** or **M365 Enterprise Desktop**.
2. Go to **`Automate > Record Actions`**.
3. Perform formatting steps **once**:
   - Select header row via **`Ctrl + Shift + Right Arrow`**.
   - Apply **Bold**, **Center**, and **Fill Color**.
   - Double-click column borders to **autofit**.
   - Apply **Currency** format to numeric columns.
4. Click **`Stop`**. Name the script cleanly (e.g., `FormatWeeklyExport`) and save to OneDrive/SharePoint.
5. On future exports (even with **10x more rows**), open **`Automate`** and click **`Run`**.

> **Why It Scales Automatically:** Unlike naive Macro Recorder fixed cells, **`Record Actions`** + `ExcelScript` easily binds to `getUsedRange()` or named `ExcelScript.Table` objects so growing monthly exports format cleanly without touching code!

---

## 2. Production TypeScript Patterns (`function main`)

### Pattern A: Auto-Format Export & Promote to Clean Table (Idempotent!)
```typescript
function main(workbook: ExcelScript.Workbook): string {
  const sheet = workbook.getActiveWorksheet();
  const used = sheet.getUsedRange();
  if (!used) {
    return "SKIPPED: Empty worksheet.";
  }

  // Idempotent: reuse existing table if already converted
  let table = sheet.getTables()[0];
  if (!table) {
    table = sheet.addTable(used.getAddress(), true);
    table.setName("tblReportExport");
  }
  table.setPredefinedTableStyle("TableStyleMedium2");

  // Header styling (#0F172A Navy fill, white bold Segoe UI)
  const header = table.getHeaderRowRange();
  header.getFormat().getFill().setColor("#0F172A");
  header.getFormat().getFont().setColor("#FFFFFF");
  header.getFormat().getFont().setBold(true);
  header.getFormat().getFont().setName("Segoe UI");
  header.getFormat().setVerticalAlignment(ExcelScript.VerticalAlignment.center);
  header.getFormat().setRowHeight(26);

  // Format currency column dynamically if header exists
  const amountCol = table.getColumnByName("Amount");
  if (amountCol) {
    const body = amountCol.getRangeBetweenHeaderAndTotal();
    body.setNumberFormatLocal("#,##0.00");
  }

  // Autofit columns & add small breathing buffer (prevents ### overflow!)
  const fullRange = table.getRange();
  fullRange.getFormat().autofitColumns();
  const colCount = fullRange.getColumnCount();
  for (let c = 0; c < colCount; c++) {
    const colRange = fullRange.getColumn(c);
    const currentW = colRange.getFormat().getColumnWidth();
    colRange.getFormat().setColumnWidth(Math.min(currentW + 12, 260));
  }

  // Hide gridlines & freeze header row
  sheet.setShowGridlines(false);
  sheet.getFreezePanes().freezeRows(1);

  return `OK: Formatted ${table.getRowCount()} rows in ${table.getName()}.`;
}
```

### Pattern B: Move Completed Rows to Archive Table (Bulk Array, Zero Loops!)
```typescript
function main(workbook: ExcelScript.Workbook): { archived: number; remaining: number } {
  const activeTbl = workbook.getTable("tblTasks");
  const archiveTbl = workbook.getTable("tblArchive");
  if (!activeTbl || !archiveTbl) {
    throw new Error("Missing required table: tblTasks or tblArchive.");
  }

  const body = activeTbl.getRangeBetweenHeaderAndTotal();
  if (!body || body.getRowCount() === 0) {
    return { archived: 0, remaining: 0 };
  }

  const headers = activeTbl.getHeaderRowRange().getValues()[0].map(String);
  const statusCol = headers.indexOf("Status");
  if (statusCol < 0) {
    throw new Error("Column 'Status' not found in tblTasks.");
  }

  const values = body.getValues();
  const toArchive: (string | number | boolean)[][] = [];
  const rowsToKeep: (string | number | boolean)[][] = [];

  for (const row of values) {
    const statusText = String(row[statusCol] ?? "").trim().toUpperCase();
    if (statusText === "DONE" || statusText === "COMPLETED") {
      toArchive.push(row);
    } else {
      rowsToKeep.push(row);
    }
  }

  // Bulk append to Archive table
  if (toArchive.length > 0) {
    archiveTbl.addRows(-1, toArchive);
    // Replace active table body cleanly (far faster than deleting rows one-by-one!)
    const rowCount = activeTbl.getRowCount();
    if (rowCount > 0) {
      activeTbl.deleteRowsAt(0, rowCount);
    }
    if (rowsToKeep.length > 0) {
      activeTbl.addRows(-1, rowsToKeep);
    }
  }

  return { archived: toArchive.length, remaining: rowsToKeep.length };
}
```

### Pattern C: Accept & Return Typed JSON Payloads (Power Automate Ready!)
Always use **ISO-8601 (`YYYY-MM-DD`)** strings across JSON boundaries — Excel stores dates internally as numeric serials since `1899-12-30`!

```typescript
interface OrderPayload {
  orderId: string;
  customer: string;
  amount: number;
  orderDate: string; // ISO "YYYY-MM-DD"
}

interface SummaryOutput {
  insertedCount: number;
  totalRevenue: number;
  latestDateIso: string;
}

function excelSerialToIso(value: string | number | boolean): string {
  if (typeof value === "number" && value > 20000 && value < 80000) {
    const dt = new Date(Math.round((value - 25569) * 86400 * 1000));
    return dt.toISOString().slice(0, 10);
  }
  return String(value ?? "");
}

function main(
  workbook: ExcelScript.Workbook,
  newOrdersJson: string = "[]"
): SummaryOutput {
  const table = workbook.getTable("tblOrders");
  if (!table) {
    throw new Error("Table 'tblOrders' not found.");
  }

  const incoming: OrderPayload[] = JSON.parse(newOrdersJson);
  if (incoming.length > 0) {
    const rows = incoming.map((o) => [o.orderId, o.customer, Number(o.amount), o.orderDate]);
    table.addRows(-1, rows);
  }

  const body = table.getRangeBetweenHeaderAndTotal();
  if (!body || body.getRowCount() === 0) {
    return { insertedCount: 0, totalRevenue: 0, latestDateIso: "" };
  }

  const data = body.getValues();
  let total = 0;
  let latest = "";

  for (const row of data) {
    const amt = Number(row[2]);
    if (!Number.isNaN(amt)) total += amt;
    const iso = excelSerialToIso(row[3]);
    if (iso > latest) latest = iso;
  }

  return {
    insertedCount: incoming.length,
    totalRevenue: Math.round(total * 100) / 100,
    latestDateIso: latest
  };
}
```

### Pattern D: Arabic / UTF-8 / RTL Report Generation
- TypeScript strings are **natively UTF-8** — Arabic, French, Turkish, CJK, and emoji (`▲`, `▼`) work identically on Windows, Mac, Linux cloud runners, and Web!
- **RTL caveat:** Check whether the active `ExcelScript` API version exposes sheet RTL direction; when unsupported by Office Scripts API, **keep your template worksheet pre-configured with `Page Layout > Sheet Right-to-Left`** (`sheet_view.rightToLeft = True`) and write values/styles into the existing RTL sheet!
- **Locale number safety:** Never parse formatted strings like `"1.234,56"` using `parseFloat()`; read raw numeric values via `getValues()`, not `getTexts()`.

---

## 3. Excel for the Web Compatibility & Hard Limits

| Limit / Behavior | Detail | Workaround |
| :--- | :--- | :--- |
| **Max cells per range call** | ~`5,000,000` cells max; payload cap **5 MB** per call | Chunk bulk writes in batches of `5,000–10,000` rows. |
| **No `console.log` spam / script timeout** | Power Automate `Run script` times out at **120 seconds** | Avoid cell-by-cell `.setValue()` inside loops; use `.setValues()`. |
| **No external `fetch()` inside Power Automate** | Cloud `Run script` **blocks outbound `fetch()`** for security | Do HTTP calls in Power Automate `HTTP` connector and pass JSON into `main()`. |
| **No UserForms / dialogs / events** | Cannot pop up `MsgBox`, `UserForm`, or run on `Workbook_Open` | Use **Power Apps**, **Microsoft Forms**, or Power Automate triggers. |
| **No `.xlsb` or local `C:\` paths** | Only operates on **`.xlsx`** stored in **OneDrive / SharePoint** | Migrate binary/local files to `.xlsx` on SharePoint document libraries. |
| **Chart & Pivot refresh** | `workbook.refreshAllDataConnections()` limited on Web | Use direct `ExcelScript` aggregation arrays or refresh Power Query in Desktop. |

---

## 4. Production Template & Real Catalog Video References
- **Copy-Ready Overdue Alerts JSON Exporter:** [`../../../templates/office_scripts/ExportAlertsToJson.ts`](../../../templates/office_scripts/ExportAlertsToJson.ts) — Reads `tbl_AR` / `tblAlerts` (or `Alerts` worksheet fallback), skips closed/paid rows, handles Excel serial dates & ISO-8601 safely, classifies `CRITICAL`/`HIGH`/`MEDIUM`/`INFO` severity, caps payload (`maxAlerts` `1..500`), and returns typed JSON + `markdownSummary` ready for Power Automate Teams/Outlook/Slack flows (zero secrets, zero outbound `fetch()`).
- **Office Scripts Auto-Format Reports:** *Automate Reports in Excel using Office Scripts - Time Saving Tip to Auto Format Reports* — Sharon Smith (`4.7 min`): https://www.youtube.com/watch?v=z-62JPTqgiw
- **Intro to Office Scripts:** *Introduction to Office Scripts & How to Tweak Macros to Automate Tasks in Excel* — Leila Gharani (`14.3 min`): https://www.youtube.com/watch?v=fny4zUycp_w
- **Archive Completed Tasks (Office Scripts + PA):** *Automatically Move Completed Tasks to an Archive (with Excel Office Scripts & Power Automate)* — Leila Gharani (`20.1 min`): https://www.youtube.com/watch?v=Y7PoYlZUMgo
