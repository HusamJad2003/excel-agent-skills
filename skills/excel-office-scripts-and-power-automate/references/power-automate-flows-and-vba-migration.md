# Power Automate Flows & VBA vs. Office Scripts Migration Guide

End-to-end cloud orchestration wiring **Office Scripts** (`ExcelScript`) into **Power Automate** for scheduled formatting, personalized email dispatch, SharePoint pipelines, and Microsoft Forms sync — plus the complete **VBA vs. Office Scripts** architectural decision table.

---

## 1. Core Power Automate + Excel Flow Recipes

All Excel Online (Business) actions operate on **`.xlsx` files hosted in OneDrive for Business or SharePoint Online**.

### Flow 1: Scheduled Report Formatting & Archive (Daily / Weekly)
1. **Trigger:** `Recurrence` -> Every `1 Week` (e.g., Monday `07:00`, set explicit timezone!).
2. **Action 1:** `SharePoint — Get files (properties only)` -> Filter: `endswith(FileLeafRef,'.xlsx') and contains(FileLeafRef,'WeeklyExport')`.
3. **Action 2:** `Apply to each` (enable **Concurrency = 1** if writing to a shared master workbook to avoid lock collisions!).
4. **Action 3:** `Excel Online (Business) — Run script`:
   - `Location`: SharePoint Site
   - `Document Library`: `Shared Documents`
   - `File`: `Identifier` (dynamic!)
   - `Script`: `FormatWeeklyExport`
5. **Action 4:** `Condition` -> If output starts with `"OK:"`, send Teams/Outlook summary alert; else alert admin channel!

### Flow 2: Personalized Email Reports from Excel + Attachments
Inspired by Leila Gharani & Chandoo catalog workflows:
1. **Trigger:** `Manually trigger a flow` (or `Recurrence` on 1st of month).
2. **Action 1:** `Excel Online (Business) — Run script` -> returns JSON array `[{ email, fullName, filePath, monthSummary }]`.
3. **Action 2:** `Parse JSON` (paste sample output to generate strict schema).
4. **Action 3:** `Apply to each` recipient:
   - `SharePoint / OneDrive — Get file content using path` (`item()['filePath']`)
   - `Office 365 Outlook — Send an email (V2)`:
     - **To:** `email`
     - **Subject:** `Monthly Report — @{items('Apply_to_each')?['monthSummary']}`
     - **Attachments:** File Name + File Content bytes
     - *(Wait/retry note: add brief `Delay` of `1–2 sec` if sending >50 emails to avoid Outlook throttling!)*

### Flow 3: Microsoft Forms -> Excel Table Sync (+ Instant Alert)
1. **Trigger:** `Microsoft Forms — When a new response is submitted`.
2. **Action 1:** `Microsoft Forms — Get response details`.
3. **Action 2:** `Excel Online (Business) — Add a row into a table` (target `tblSubmissions` with explicit `ResponseId` column for deduplication!).
4. **Action 3 (optional):** `Run script` -> validate/normalize Arabic text, assign ticket ID, compute SLA due date.

### Flow 4: Return Clean Excel File to PDF (Zero VBA!)
- Power Automate `OneDrive for Business — Convert file` (`Target type: PDF`) converts formatted `.xlsx` sheets cleanly to PDF without desktop Excel running!
- *(Tip: set clean `PrintArea`, `A4/Letter`, and `Fit Sheet on One Page` in the `.xlsx` template first so the converted PDF never splits columns across pages!)*

### Flow 5: Overdue Alerts JSON → Teams / Outlook / Slack (`ExportAlertsToJson.ts`)
- Wire [`../../../templates/office_scripts/ExportAlertsToJson.ts`](../../../templates/office_scripts/ExportAlertsToJson.ts) directly into `Excel Online (Business) — Run script`:
  1. Pass `preferredSource` (`"tbl_AR"` or `"Alerts"`), optional `asOfDateOverrideIso` (`"YYYY-MM-DD"`), and `maxAlerts` (`100`).
  2. Read the returned JSON (`alertCount`, `totalOverdueAmount`, `countsBySeverity`, `alerts[]`, `markdownSummary`).
  3. Post `markdownSummary` only when `alertCount > 0` via Teams/Slack/Outlook connectors (zero hardcoded webhooks inside Excel!).

---

## 2. Production `Run script` Wiring Rules & Error Traps

| Trap | Why It Breaks | Exact Fix |
| :--- | :--- | :--- |
| **`409 Conflict / File is locked`** | Desktop user has file open OR parallel `Apply to each` hits same workbook | Set `Apply to each` **Concurrency Control ON = `1`** + retry policy **Exponential Interval (4 retries)**. |
| **Dynamic filename fails `Add a row`** | Power Automate requires Table GUID/ID when path changes dynamically | Use **`Run script`** instead of `Add a row` — scripts find tables **by name (`getTable("tblOrders")`)**! |
| **Dates shift by 1 day** | Timezone conversion UTC <-> local + Excel serial math | Pass **ISO-8601 `"YYYY-MM-DD"` strings** everywhere; never send raw locale `"03/04/2026"`. |
| **Script returns `undefined` in PA** | Forgot `: ReturnType` or returned non-JSON class instance | Return plain `{ status, count, total }` primitives/arrays only. |
| **SharePoint throttling / timeout** | Large `Run script` takes > 120 s | Batch inside script with `getValues()`/`setValues()` (never row-by-row `.addRow()` inside loops!). |
| **Stale script version runs** | Edited script locally but forgot Save | Re-save script in **Excel > Automate > Code Editor** before running Power Automate test. |

### Shareable Script Governance
- Save shared team scripts in a **SharePoint Site** (`Share` toggle -> *"Everyone in site"*), **not** an individual employee's personal OneDrive (avoids breaking scheduled flows when someone changes roles or leaves!).
- For unattended enterprise flows, use a **Service Account** owning the SharePoint connection.

---

## 3. Complete VBA vs. Office Scripts Migration Decision Table

| Capability | **VBA (`.xlsm`)** | **Office Scripts (`Automate` TS)** | Winner / Guidance |
| :--- | :--- | :--- | :--- |
| **Runs in Excel for the Web / Teams?** | **NO** | **YES (native)** | **Office Scripts** |
| **Runs unattended on schedule (PC off)?** | **NO** (requires open Desktop/Task Scheduler) | **YES (via Power Automate)** | **Office Scripts** |
| **Passes IT Mark-of-the-Web / Macro blocks?** | Blocked by default (needs Unblock/Trusted Loc) | **YES (cloud sandboxed, zero `.xlsm`)** | **Office Scripts** |
| **Desktop speed on 500k rows?** | **Very fast** (`Variant` arrays) | Slower (5 MB cloud payload cap) | **VBA** (or Power Query) |
| **Interactive `UserForm` / Splash / Login UI?** | **YES** (full desktop CRUD apps) | **NO** (zero UI dialogs) | **VBA** (or Power Apps) |
| **Events (`Workbook_Open`, `Worksheet_Change`)?** | **YES** | **NO** (manual/button/PA trigger) | **VBA** |
| **Local disk `C:\` files / Printer / COM?** | **YES** (Word, Outlook, **PowerPoint bridge**) | **NO** (SharePoint/OneDrive + PA only) | **VBA** |
| **Works on Office 2016/2019/2021 perpetual?** | **YES** | **NO** (M365 license required) | **VBA** |
| **Cross-platform (Windows + Mac)** | Partial (no ActiveX/Dictionary on Mac) | **YES (100% identical TS engine)** | **Office Scripts** |
| **Arabic / Unicode source code safety** | Requires pure-ASCII + `ChrW` / `ADODB.Stream` | **Native UTF-8 strings** | **Office Scripts** |
| **Git / Code Review friendliness** | Poor (binary `vbaProject.bin`, manual `.bas` export) | **Excellent (plain `.osts`/TS text)** | **Office Scripts** |
| **IT disabled `Automate` tab?** | Unaffected | **Unavailable!** | **VBA / Hyperlinks / Python** |

### Recommended Hybrid Strategy (Best Practice 2026)
- **Keep VBA** for: standalone desktop **Company App Shells / UserForms / POS**, heavy local file loops, **Excel -> PowerPoint `.pptx` automation**, and offline/perpetual-license clients.
- **Migrate to Office Scripts + Power Automate** for: **recurring weekly/monthly report formatting**, **cloud SharePoint archiving**, **automated email blasts**, **Forms sync**, and **macro-restricted corporate tenants**.
- **For AI-driven one-shot analysis & formulas (`Copilot`, `Agent Mode`, `=PY()`, `openpyxl`):** route to sibling skill **`excel-ai-copilot-python-and-openpyxl`**! *(Note: prior craft on `Copilot` & `AI Agent Mode` — including `Excel Labs`, `Try Claude` toggle, `Web Search`, and `31 s` / `42 s` benchmarks — is preserved there!)*

---

## 4. Real Catalog Video References
- **Do You Need to Switch from VBA to Office Scripts?:** *Do You Need to SWITCH from Excel VBA Macros to Office Scripts?* — Leila Gharani (`13.0 min`): https://www.youtube.com/watch?v=DOvHqukAGTY
- **Power Automate + Office Scripts Format Every File:** *Power Automate + Office Scripts: Format Every Excel File* — Leila Gharani (`12.1 min`): https://www.youtube.com/watch?v=v-_joMcPpLI
- **Email Excel Reports (1-Click Automation):** *Email Excel Reports with Power Automate & Office Scrips - One Click Automation* — Chandoo (`33.5 min`): https://www.youtube.com/watch?v=eeCqaokSSoQ
- **Personal Email Attachments from Excel:** *How to Use Power Automate to Send Emails from Excel with PERSONAL Attachments* — Leila Gharani (`11.2 min`): https://www.youtube.com/watch?v=ku0NM9jhp-A
- **Power Automate Tricks:** *Streamline Excel: Power Automate Tricks You Need to Know!* — Leila Gharani (`14.6 min`): https://www.youtube.com/watch?v=YBi9PgbnfLQ
- **Sync Excel + Microsoft Forms:** *How to Sync Microsoft Excel with Microsoft Forms Responses Using Power Automate* — Chester Tugwell (`7.3 min`): https://www.youtube.com/watch?v=zbUH6a8K7bM
