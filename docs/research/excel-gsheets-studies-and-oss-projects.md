# Excel & Google Sheets Research Studies, Standards & Open-Source Projects (`v1.6`)

> **Purpose:** Ground `excel-agent-skills` not only in `22,742` YouTube tutorials (`5,417` mined chapter headings), but also in **peer-reviewed spreadsheet error research**, **institutional accounting governance standards**, **modern 2024–2026 platform specifications**, and **production open-source GitHub architectures** for both **Microsoft Excel** and **Google Sheets**.

---

## 1. Peer-Reviewed Spreadsheet & Data-Entry Error Studies

| Study / Body | Core Empirical Finding | Engineering Control Inside `excel-agent-skills` |
| :--- | :--- | :--- |
| **Panko Field Audits** *(Univ. of Hawaii)* | **`~94%`** of audited operational spreadsheets contain at least one error; early aggregate formula-cell error rate (CER) estimated at **`~5.2%`**. | Mandatory `Checks` tab (`BALANCED = 0.00`), peer review, and automated error sweeps (`#REF!`/`#NAME?`/`#VALUE!`/`###`). |
| **Powell, Baker & Lawson** *(Decision Support Systems, 2008; Dartmouth)* | Critiqued early `5.2%` aggregation methodology; rigorous standardized audits measured **`0.9%–1.8%` formula CER** — still causing multi-million-dollar bottom-line misstatements. | Enforce formula consistency across rows (no broken drag ranges), **no embedded hardcodes** in formulas, and independent formula-audit checks. |
| **EuSpRIG "Horror Stories" Archive** *(1999–Present)* | Silent-failure model: spreadsheets execute bad logic confidently without crashing. | Hard format guardrails (`.xlsx`/`.xlsm`, NEVER `.xls`!), lineage tracking (zero manual copy-paste between silos), and version locks. |
| **Barchard & Pace (2011) & Clinical Data Audits (NIH)** | Single human data-entry error rate: **`0.5%–4%` per field** (up to `6%` in raw clinical logs). **Visual self-checking fails (`~0.8%` errors survive)**. **Double Data Entry (DDE)** drives errors down to **`<= 0.01%`**. | Append-only **Staging → Validate → Post** pipeline, **hash/batch totals & record-count checks**, `@` Text lock for 14+ digit IDs, and dual-keying on high-risk postings (bank totals / payroll / blind cash counts!). |

### Four Landmark EuSpRIG Case Studies & Direct Technical Lessons
1. **JPMorgan "London Whale" (2012 · `$6.2B–$6.5B` loss):** VaR Excel model used manual copy-paste across files and **divided by the sum instead of the average** of two rates, halving reported volatility. → *Lesson:* Eliminate cross-file manual copy-paste (use Power Query / `IMPORTRANGE` / Database) + independent check formulas & sanity ranges.
2. **Reinhart & Rogoff (2010/2013 · Economic Growth Study):** An `AVERAGE(...)` formula **silently omitted 5 high-debt countries**, flipping average growth from **`+2.2%`** to **`-0.1%`**. → *Lesson:* Use structured Excel **Tables (`Ctrl+T`)** (`tbl[Col]`) instead of fragile static row bounds (`A1:A15`).
3. **Public Health England COVID-19 (2020 · `~16,000` missing cases):** Legacy `.xls` templates hit the **`65,536`-row ceiling** and silently truncated incoming test rows. → *Lesson:* **Ban `.xls` (`BIFF8`) completely**; assert ingested row count == source row count before posting!
4. **MI5 Surveillance Blunder (2005):** Manual spreadsheet target-list processing mis-mapped hundreds of innocent phone numbers. → *Lesson:* Primary-key validation, checksum/length verification, and immutable `sys_AuditLog` sign-off before external dispatch.

---

## 2. Institutional Governance & Modeling Standards

- **ICAEW Twenty Principles for Good Spreadsheet Practice** *(Institute of Chartered Accountants in England & Wales)*:
  - *Environment:* Define spreadsheet role (P1), adopt 1 corporate standard (P2), train users (P3), collaborate & peer-review (P4).
  - *Design & Build:* Confirm spreadsheet is the right tool (P5), design for the audience (P6), include an **`About` / `Welcome` / `Home` sheet** (P7), design for longevity (P8).
  - *Integrity & Structure:* Logical consistent layout (P9), **strictly separate Data, Calculations & Presentation** (P10), keep formulas simple (P11), **never embed hard-coded constants inside formulas** (P12).
  - *Control & Risk:* Thorough checks (P13), protect formula/system cells (P14), plus version control, backups, audit logs & ongoing maintenance (P15–P20).
- **FAST Standard** *(Flexible, Appropriate, Structured, Transparent — officially ICAEW-recognized)*:
  - Consistent sheet color/tab taxonomy, single timeline aligned left-to-right across all calculation tabs, **sign convention clarity**, corkscrew roll-forwards (`Opening + Additions - Reductions = Closing`), short auditable formulas (`<= 1–2` logical steps per line!), and explicit **no-circularity** or toggle-switched circularity controls.

---

## 3. Excel (`M365`) vs Google Sheets (`2026`) Technical Ceiling & Feature Parity

| Capability / Limit | Microsoft Excel (`M365` Desktop) | Google Sheets (`2026` Verified) |
| :--- | :--- | :--- |
| **Cell Budget / Grid** | `1,048,576` rows × `16,384` cols **per sheet** (`17.1B` cells theoretical; RAM-bound) | **`20,000,000` cells** per workbook (*doubled from 10M!*), `18,278` cols (`ZZZ`), `~100 MB` cap |
| **External Link Caps** | Desktop linked workbooks / Power Query (local/cloud) | `IMPORTRANGE`: **`10 MB`/request** (`~50` calls recommended) · `IMPORT*`: `50` · `GOOGLEFINANCE`: `1,000` |
| **Automation Engine** | VBA (desktop), Office Scripts (TS), Power Automate | **Google Apps Script** (V8 JS): **`6 min`** runtime, **`30s`** custom fn, **`90m` (Gmail) / `6h` (Workspace)** daily triggers, `30` concurrent |
| **Mail / API Quotas** | Outlook COM (desktop) / Power Automate | `MailApp`: `100` (Gmail) / `1,500` (Workspace)/day · `UrlFetchApp`: `20K` / `100K`/day · Sheets API: **`300 rpm`** (`429` backoff) |
| **State & Concurrency** | Single-file lock (`xlsm` SharePoint co-auth limited) | Native real-time multi-user + **`LockService`** + `PropertiesService` (`500 KB`, `9 KB/val`) + `CacheService` (`100 KB/key`, `6h` TTL) |
| **Modern Formulas** | `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE`, `REGEX*`, `LAMBDA`, `=PY()` *(legacy builds return `#NAME?`!)* | `QUERY()`, `ARRAYFORMULA`, `REGEX*`, `FILTER`, `LAMBDA`/`MAP`/`REDUCE`/`SCAN`, **Named Functions**, **Tables** |
| **Big-Data Bridge** | Power Query + Power Pivot / Data Model (millions of rows) | **Connected Sheets** (**BigQuery** server-side queries!) |
| **Best Role** | Heavy financial models, VBA desktop POS/thermal print, offline ERPs | Multi-user live forms, cloud CRMs, zero-server Web Apps (`doGet`/`doPost`), team ops |

---

## 4. Verified Open-Source GitHub Projects & Libraries

### A. Core Spreadsheet Engines (Choose the Right Stack)
| Library / Repo | Language / Runtime | Best Use Case | Trade-Off / Note |
| :--- | :--- | :--- | :--- |
| **[`dream-num/univer`](https://github.com/dream-num/univer)** | TypeScript / Web | Embeddable enterprise web spreadsheet editor (self-hosted Sheets/Excel UI) | Modern successor to archived `Luckysheet` |
| **[`SheetJS/sheetjs`](https://github.com/SheetJS/sheetjs)** (`xlsx`) | JS / TS / Node | Ultra-fast multi-format read/write (`XLSX`, `XLSB`, `XLS`, `ODS`, `CSV`) | Community npm lags CDN; rich styling requires Pro |
| **[`exceljs/exceljs`](https://github.com/exceljs/exceljs)** | JS / TS / Node (MIT) | Heavily styled `.xlsx` reports, borders, images, data validation | Larger bundle & slower than SheetJS on huge files |
| **[`xlwings/xlwings`](https://github.com/xlwings/xlwings)** | Python ↔ Desktop Excel | Automate native Excel COM, Python UDFs, live dashboards | Needs Excel desktop for COM mode |
| **[`burnash/gspread`](https://github.com/burnash/gspread)** | Python ↔ Google Sheets | Clean Pythonic API wrapper for reading, writing & sharing Sheets | Respect `300 rpm` Sheets API quota + batch calls |
| **[`ClosedXML/ClosedXML`](https://github.com/ClosedXML/ClosedXML)** | C# / .NET | Object-oriented server-side `.xlsx` generation without Excel installed | Clean wrapper over verbose OpenXML SDK |

### B. Real Production Google Sheets + Apps Script Open-Source Business Apps
| Repository | Architecture & Domain | Key Reusable Pattern |
| :--- | :--- | :--- |
| **[`rameezscripts/wholesale-distribution-management-system-google-sheets-apps-script`](https://github.com/rameezscripts/wholesale-distribution-management-system-google-sheets-apps-script)** | 21-module Wholesale ERP (FIFO inventory, POs, deliveries, salesman commissions, P&L, RBAC + React/DataTables Web App) | Normalized Sheet tabs as DB + Apps Script API + RBAC Web UI |
| **[`wannabeweb3guy/solid-inventory-management-system`](https://github.com/wannabeweb3guy/solid-inventory-management-system)** | Small-business multi-sheet inventory + mobile-friendly Apps Script HTML/CSS/JS app | **Static timestamping** (prevents `=TODAY()` corruption!) + smart row detection |
| **[`samuelgursky/invoicing`](https://github.com/samuelgursky/invoicing)** | Automated Sheet-row → Google Docs template → PDF invoicing | Auto-versioning by Job ID + Drive folder archival + custom menu |
| **[`touhidulislam1999/Order-Management-and-Invoice-System-Using-Google-Apps-Script`](https://github.com/touhidulislam1999/Order-Management-and-Invoice-System-Using-Google-Apps-Script)** | End-to-end Google Forms → Sheets → Drive invoice pipeline | Zero-server customer intake + payment confirmation tracking |
| **[`Brmanzo/Google-Sheets-Accounting-Tools`](https://github.com/Brmanzo/Google-Sheets-Accounting-Tools)** | JavaScript Apps Script accounting & inventory flow helpers | Reusable modular ledger scripts |

---

## 5. Sources Referenced
- Panko (field audits) & Powell, Baker & Lawson (*Decision Support Systems*, 2008) — https://www.eusprig.org/
- ICAEW *Twenty Principles for Good Spreadsheet Practice* & FAST Standard — https://www.fast-standard.org/
- Microsoft Excel (`GROUPBY`, `PIVOTBY`, `TRIMRANGE`, `REGEX*`, `=PY()`) — https://support.microsoft.com/excel
- Google Workspace / Sheets (`20M` cell limit, Apps Script Quotas, API rate limits) — https://developers.google.com/apps-script/guides/services/quotas
- Barchard & Pace (2011) / NIH clinical data-entry error benchmarks (single vs visual check vs double-entry verification)
