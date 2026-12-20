# 28-Skill Excel Agent Architecture Matrix (`v1.3`)

Complete map of all **28 standalone AI Agent Skills** inside **`excel-agent-skills`** — **`1` Master Studio Orchestrator + `27` Granular `excel-*` Specialist Skills** across **5 operational domains** (`D1=7` incl. `#26 Color Theory & Palettes` and `#27 Typography, Fonts & Cell Styling`; `D2=5` incl. `#28 Alerts, Notifications & Reminders`; `D3=4`; `D4=3`; `D5=8` incl. `#24 Corporate Accounting & GL` and `#25 Data Entry Operations & QA`).

*(Note: detailed section tables below reflect the v1.0 baseline — see `skills/*/SKILL.md` for all 28 current skills.)*

> **Universal Protocol:** Every skill follows [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md): **works natively in any human language** (LTR / RTL / CJK / Indic / BiDi), runs a **mandatory 2-round max interactive discovery interview** before building (with a fast-track *"use recommended defaults"* option), and enforces an **Anti-AI-Slop Craft & Verification Gate**.

---

## 1. Architecture Overview (1 Orchestrator + 5 Domains · 23 Skills)

```mermaid
flowchart TB
    ORCH["excel-studio-orchestrator<br/>Master Brief · 2-Round Intake · 22-Skill Router · Mandatory PDF"]
    PROTO["Universal Multilingual, Intake & Craft Protocol"]
    D1["D1: Company UI & Core Craft (5 Skills)"]
    D2["D2: Macros, VBA & Automation (4 Skills)"]
    D3["D3: Formulas, Cleaning, PQ & Stats (4 Skills)"]
    D4["D4: Dashboards, Charts & Micro-UX (3 Skills)"]
    D5["D5: Business Apps, Valuation, MCP & AI (6 Skills)"]

    ORCH --- PROTO
    ORCH --> D1
    ORCH --> D2
    ORCH --> D3
    ORCH --> D4
    ORCH --> D5
```

> **Cross-Repo Companion (PowerPoint Macros & Micro-Interactions):** For `.pptm` Slide Show VBA, quiz scoring macros, Excel→PowerPoint deck automation bridges, and hover/click micro-interactions inside PowerPoint, pair with **`powerpoint-agent-skills`** Skill #27 (`ppt-vba-macros-and-micro-interactions`).

---

## 2. Master Studio Orchestrator (`1` Flagship Skill)

| Skill Name (`skills/<name>/`) | Core Capability | Use When |
| :--- | :--- | :--- |
| [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) | 2-round discovery interview, locale/separator/RTL lock, palette & macro/no-macro decision, unified handoff across all 22 specialists, Portable Swarm Mode, mandatory EN guide PDF reference | Broad requests, multi-skill Company OS builds, accounting-to-ERP projects, or unknown skill selection |

---

## 3. Complete 22-Skill Specialist Directory

### Domain 1 — Company UI & Core Craft (`5` Skills)

| Skill Name (`skills/<name>/`) | Core Capability | Real-World Tasks |
| :--- | :--- | :--- |
| [`excel-company-interface-app-shell`](../../skills/excel-company-interface-app-shell/SKILL.md) | **Flagship:** Desktop-app shell inside Excel — Splash/Login, Dark/Light Sidebar (LTR+RTL), `customUI14.xml` / `SHOW.TOOLBAR` kiosk toggle, `xlSheetVeryHidden` role gating, no-VBA `Ctrl+K` & VBA modes | Company OS workbooks, client portals, safe restore/exit chrome |
| [`excel-ribbon-buttons-and-shortcuts`](../../skills/excel-ribbon-buttons-and-shortcuts/SKILL.md) | Official M365 Ribbon click paths, 45+ Win/Mac shortcuts, QAT cockpit, RibbonX `customUI14.xml`, locale `,`/`;` & RTL key-tips | Fast navigation, exact Ribbon lookups, custom team tabs |
| [`excel-spreadsheet-design-and-themes`](../../skills/excel-spreadsheet-design-and-themes/SKILL.md) | 3-tier color tokens, 60-30-10, WCAG AA contrast, colorblind-safe Okabe-Ito, script-safe fonts, `###`-free widths, `Data`/`Calc`/`UI`/`Archive` layers | Rebranding workbooks, fixing ugly/cluttered sheets, RTL fonts |
| [`excel-printing-pdf-and-page-setup`](../../skills/excel-printing-pdf-and-page-setup/SKILL.md) | 1-page Print Area, Landscape/Portrait, `Fit Sheet on One Page`, `Print Titles`, `Print Active Sheets` + mandatory Ungroup, `A4` vs `Letter`, batch PDF export | Fixing cut-off printouts, invoice/dashboard PDF packs |
| [`excel-forms-data-entry-and-validation`](../../skills/excel-forms-data-entry-and-validation/SKILL.md) | Operator forms, Form Controls, cascading dropdowns, duplicate blockers, timestamps, barcode/scanner text-ID rules, protected input-only sheets | High-speed error-free Data Entry desks & intake logs |

### Domain 2 — Macros, VBA & Automation (`4` Skills)

| Skill Name (`skills/<name>/`) | Core Capability | Real-World Tasks |
| :--- | :--- | :--- |
| [`excel-macro-recorder-and-no-code-automation`](../../skills/excel-macro-recorder-and-no-code-automation/SKILL.md) | Macro Recorder, Relative vs Absolute refs, `PERSONAL.XLSB`, no-code Paste Values transfer forms, Shape buttons, `.xlsm` guard, Trusted Locations & `Unblock` | Beginners automating repetitive formatting/transfer tasks safely |
| [`excel-vba-core-and-error-handling`](../../skills/excel-vba-core-and-error-handling/SKILL.md) | `Option Explicit`, speed guards (`ScreenUpdating`/`Calculation`/`EnableEvents`), `Variant` arrays, Win/Mac Dictionary safety, `ErrHandler` + AuditLog, Events, Unicode `ChrW` & `ADODB.Stream` | Production-grade, fast, crash-safe VBA engineering |
| [`excel-vba-userforms-and-crud-apps`](../../skills/excel-vba-userforms-and-crud-apps/SKILL.md) | Flat-UI Splash/Login UserForms, `MultiPage` app shells, full CRUD + `Next`/`Prev` + live `ListBox` search, hover/click **micro-interactions**, status toasts, progress bars, image preview & receipt printing | Custom desktop apps inside `.xlsm` (CRM, POS, HR, Inventory) |
| [`excel-office-scripts-and-power-automate`](../../skills/excel-office-scripts-and-power-automate/SKILL.md) | Zero-macro `Automate` TypeScript (`ExcelScript.Workbook`), JSON payloads, Excel-for-Web compatibility, Power Automate email/SharePoint/scheduled flows, VBA-vs-Scripts matrix | Cloud teams collaborating on Excel Web / SharePoint / Teams |

### Domain 3 — Formulas, Cleaning, Power Query & Stats (`4` Skills)

| Skill Name (`skills/<name>/`) | Core Capability | Real-World Tasks |
| :--- | :--- | :--- |
| [`excel-formulas-dynamic-arrays-and-lambda`](../../skills/excel-formulas-dynamic-arrays-and-lambda/SKILL.md) | `XLOOKUP`, `INDEX/MATCH`, `SUMIFS`/`SUMPRODUCT`, `FILTER`/`UNIQUE`/`SORT`/`SEQUENCE`, `VSTACK`/`HSTACK`/`TOCOL`/`WRAPROWS`, `LET`/`LAMBDA`, `GROUPBY`/`PIVOTBY`, `TEXTSPLIT`, `PMT`/`XIRR`, `#SPILL!` & `,`/`;` safety | Dynamic reporting formulas replacing brittle nested legacy logic |
| [`excel-data-cleaning-and-tables`](../../skills/excel-data-cleaning-and-tables/SKILL.md) | `Ctrl+T` Tables + structured refs, `TRIM`/`CLEAN`/`CHAR(160)`, Arabic Alef/Ya/Tatweel normalization, `Flash Fill`, `Text to Columns`, `Remove Duplicates`, blank fill-down, date/number rescue | Dirty ERP/web exports needing repeatable cleanup |
| [`excel-power-query-etl-and-m-code`](../../skills/excel-power-query-etl-and-m-code/SKILL.md) | Folder/CSV/XLSX/PDF/Web/SAP ETL, `~$` temp exclusion, `Unpivot`, `Merge`/`Append`, M functions & parameters, Query Folding, `Reference` vs `Duplicate`, `>1,048,576` rows to Data Model | One-click `Refresh All` pipelines & multi-file consolidation |
| [`excel-statistics-and-megastat-addin`](../../skills/excel-statistics-and-megastat-addin/SKILL.md) | `MegaStat.xlam` install/Unblock + AR→EN/LTR fix, `Analysis ToolPak`, descriptive stats, CIs, *t*-tests, Chi-Square, ANOVA, correlation/regression, plain-language `p-value`, `Solver`/`Goal Seek` | University `STAT 110`, research stats, break-even optimization |

### Domain 4 — Dashboards, Charts & Micro-UX (`3` Skills)

| Skill Name (`skills/<name>/`) | Core Capability | Real-World Tasks |
| :--- | :--- | :--- |
| [`excel-pivot-tables-data-model-and-dax`](../../skills/excel-pivot-tables-data-model-and-dax/SKILL.md) | PivotTables, Calculated Items/Fields, `GetPivotData` OFF, Power Pivot Star Schema, DAX (`CALCULATE`, `SUMX`, `RELATED`, Time Intelligence), borderless Slicers, `Report Connections` | Multi-dimensional BI analysis & fast executive slicing |
| [`excel-charts-visuals-and-mckinsey-graphics`](../../skills/excel-charts-visuals-and-mckinsey-graphics/SKILL.md) | McKinsey Radial Bar (multi-ring Doughnut), Waterfall, Bullet, Speedometer Gauge, Bar Gantt, Heatmap, Sparklines, 100% Progress Bar, KPI Hero Cards, Okabe-Ito colorblind-safe series | Board-ready storytelling charts beyond Excel defaults |
| [`excel-interactive-dashboards-and-micro-ux`](../../skills/excel-interactive-dashboards-and-micro-ux/SKILL.md) | `Data`/`KPIs`/`Dashboard` separation, tabbed switchers, active-pill highlighting, `▲/▼` deltas, inline bars, Camera Tool snapshots, checkboxes, Split-Screen, live Excel→PPT linked charts | Interactive executive cockpits & polished micro-UX |

### Domain 5 — Business Apps, Financial Modeling, Sheets, Audit/MCP & AI/Python (`6` Skills)

| Skill Name (`skills/<name>/`) | Core Capability | Real-World Tasks |
| :--- | :--- | :--- |
| [`excel-accounting-inventory-pos-and-hr-apps`](../../skills/excel-accounting-inventory-pos-and-hr-apps/SKILL.md) | COA, Double-Entry Journal (`Debits=Credits`), Trial Balance, 3-Statement Pack, Bank Rec, VAT/E-Invoice prep, Inventory (`Reorder` alerts, FIFO/WAC), POS & Receipt, Payroll/HR, CMMS | Complete SME operational workbooks grounded in real templates |
| [`excel-erp-odoo-zoho-migration-and-bridge`](../../skills/excel-erp-odoo-zoho-migration-and-bridge/SKILL.md) | Excel ↔ Odoo / Zoho Books & Inventory / SAP / Onyx Pro / ERPNext / QuickBooks / Xero import CSVs, UTF-8 Arabic hygiene, SKU/UoM, opening balances, post-import TB reconciliation, outgrowth checklist | ERP migrations, parallel runs, batch PO/SO/journal uploads |
| [`excel-google-sheets-and-apps-script`](../../skills/excel-google-sheets-and-apps-script/SKILL.md) | `QUERY`, `IMPORTRANGE`, `ARRAYFORMULA`, `GOOGLEFINANCE`, `SPARKLINE`, `AppSheet`, Apps Script (`onOpen`/`onEdit`/time triggers, Gmail/PDF, HTML sidebars, `n8n`), Excel↔Sheets parity & RTL | Cloud-collaborative sheets, mobile field apps, webhook flows |
| [`excel-ai-copilot-python-and-openpyxl`](../../skills/excel-ai-copilot-python-and-openpyxl/SKILL.md) | M365 `Copilot`/`=COPILOT()` & Agent Mode, `=PY()` Python in Excel (`pandas`/`seaborn`), AI formula/VBA audit + prompt-injection safety, headless `openpyxl`/`xlsxwriter`/`xlwings` RTL builds | Programmatic workbook generation & AI-accelerated analytics |
| [`excel-financial-modeling-and-valuation`](../../skills/excel-financial-modeling-and-valuation/SKILL.md) | **#22:** DCF, WACC, Terminal Value (Gordon Growth + Exit Multiple), LBO sources/uses & debt sweep, 3-statement integrated forecast (`A=L+E` check = 0), revolver circular-ref toggle, 1D/2D Data Table sensitivity, SaaS ARR/NRR/Churn/Cohort, Trading Comps, CFO 4-color convention & Sharia-compatible zero-interest note | Investor models, valuation memos, board fundraising packs |
| [`excel-audit-and-mcp-workbook-control`](../../skills/excel-audit-and-mcp-workbook-control/SKILL.md) | **#23:** Multi-scope (`Selection` / `Sheet` / `Full Model`) forensic audit (buried hardcodes, broken row patterns, off-by-one `SUM`, unit/scale drift, `xlSheetVeryHidden`, broken links), `defusedxml` safe OOXML, Excel COM vs LibreOffice headless recalc, plus Excel MCP server & `OfficeCLI` selection/wiring matrix (`haris-musa`, `negokaz`, `jonemo`, `xlwings`, `OfficeCLI`) | Pre-boardroom model QA, untrusted workbook triage & live MCP agent control |

---

## 4. Top 5 End-to-End Workflows (Starting from `excel-studio-orchestrator`)

### Workflow A — Executive Company Interface App Shell (No-VBA or VBA)
0. Lock language/script (LTR/RTL), Dark/Light tokens, role model & Macro/No-Macro mode with **`excel-studio-orchestrator`**.
1. Build 3-zone shell, sidebar navigation, Splash/Login & Chrome toggle via **`excel-company-interface-app-shell`** + **`excel-spreadsheet-design-and-themes`**.
2. Wire data-entry desk via **`excel-forms-data-entry-and-validation`** (+ **`excel-vba-userforms-and-crud-apps`** & `templates/vba_modules/` if `.xlsm`).
3. Add charts & KPI micro-UX via **`excel-charts-visuals-and-mckinsey-graphics`** + **`excel-interactive-dashboards-and-micro-ux`**.
4. Lock 1-page `A4`/`Letter` PDF export via **`excel-printing-pdf-and-page-setup`**.

### Workflow B — Production Macro / VBA Desktop System
0. Decide VBA vs. Office Scripts via **`excel-studio-orchestrator`** (+ **`excel-office-scripts-and-power-automate`** check).
1. Prototype repetitive transfer steps or global helpers with **`excel-macro-recorder-and-no-code-automation`**.
2. Harden speed, error logging, Win/Mac compatibility & Unicode `ChrW` via **`excel-vba-core-and-error-handling`**.
3. Ship flat-UI `MultiPage`/CRUD/Login app via **`excel-vba-userforms-and-crud-apps`** reusing `templates/vba_modules/*.bas`.

### Workflow C — Zero-Touch Monthly ETL & Executive BI Dashboard
0. Lock data sources, size (`<> 1M rows`), refresh cadence & audience via **`excel-studio-orchestrator`**.
1. Clean edge anomalies (`CHAR(160)`, Arabic text, dates) via **`excel-data-cleaning-and-tables`** + **`excel-power-query-etl-and-m-code`**.
2. Model Star Schema & DAX measures via **`excel-pivot-tables-data-model-and-dax`** (or `GROUPBY`/`PIVOTBY` via **`excel-formulas-dynamic-arrays-and-lambda`**).
3. Render McKinsey/Economist visuals & borderless slicers via **`excel-charts-visuals-and-mckinsey-graphics`** + **`excel-interactive-dashboards-and-micro-ux`**.

### Workflow D — Accounting, Inventory & ERP (Odoo / Zoho / Onyx / SAP) Cutover
0. Lock fiscal calendar, VAT rules, currency, SKU/UoM rules & target ERP via **`excel-studio-orchestrator`**.
1. Structure COA, Double-Entry Ledger, Inventory alerts & Payroll via **`excel-accounting-inventory-pos-and-hr-apps`**.
2. Sanitize UTF-8 CSV imports, opening balances & post-import TB check via **`excel-erp-odoo-zoho-migration-and-bridge`**.
3. Optionally automate cloud notifications via **`excel-office-scripts-and-power-automate`** or **`excel-google-sheets-and-apps-script`**.

### Workflow E — Academic Stats (`STAT 110`) / AI + Python Automation
0. Confirm OS (Win/Mac), Excel language/direction & output format via **`excel-studio-orchestrator`**.
1. Install `MegaStat.xlam`, fix AR→EN/LTR & run tests/Solver via **`excel-statistics-and-megastat-addin`**.
2. For scale/CI automation, build verified `.xlsx` files via **`excel-ai-copilot-python-and-openpyxl`** (`openpyxl`/`=PY()`).

### Workflow F — Financial Valuation Model, Forensic Audit & MCP Control
0. Lock valuation basis (DCF/LBO/Comps/SaaS), currency, tax & Sharia/interest policy via **`excel-studio-orchestrator`**.
1. Build 3-statement integrated model, WACC, debt sweep & 2D sensitivities (CFO 4-color code) via **`excel-financial-modeling-and-valuation`**.
2. Run `Selection`/`Sheet`/`Full Model` forensic audit, `defusedxml` & COM/LibreOffice recalc (or wire `haris-musa`/`negokaz`/`xlwings` MCP) via **`excel-audit-and-mcp-workbook-control`**.

---

## 5. Quick-Lookup Decision Table

| User Request | Primary Skill | Companion Skill |
| :--- | :--- | :--- |
| "Build a full company dashboard/app from scratch in Arabic or English" | `excel-studio-orchestrator` | `excel-company-interface-app-shell` |
| "Hide the Ribbon, build a login screen, and mirror the sidebar RTL" | `excel-company-interface-app-shell` | `excel-vba-core-and-error-handling` |
| "What's the shortcut or Ribbon path for X / make a custom tab" | `excel-ribbon-buttons-and-shortcuts` | `excel-company-interface-app-shell` |
| "Fix ugly tables, `###` widths, contrast, or Arabic fonts" | `excel-spreadsheet-design-and-themes` | `excel-data-cleaning-and-tables` |
| "Fit this sheet cleanly onto 1 A4/Letter PDF page" | `excel-printing-pdf-and-page-setup` | `excel-vba-core-and-error-handling` |
| "Create a fast error-proof Data Entry sheet with dropdowns" | `excel-forms-data-entry-and-validation` | `excel-macro-recorder-and-no-code-automation` |
| "Record a button macro without writing VBA code" | `excel-macro-recorder-and-no-code-automation` | `excel-forms-data-entry-and-validation` |
| "Speed up slow VBA, add error logs, fix Mac error 429 or Arabic `????`" | `excel-vba-core-and-error-handling` | `excel-vba-userforms-and-crud-apps` |
| "Build a UserForm app with CRUD, live search, hover FX & toast bar" | `excel-vba-userforms-and-crud-apps` | `excel-vba-core-and-error-handling` |
| "Automate Excel on the Web or email reports via Power Automate" | `excel-office-scripts-and-power-automate` | `excel-ai-copilot-python-and-openpyxl` |
| "Replace nested `VLOOKUP` with `XLOOKUP`, `FILTER`, `LAMBDA`, `GROUPBY`" | `excel-formulas-dynamic-arrays-and-lambda` | `excel-data-cleaning-and-tables` |
| "Combine 12 messy monthly Excel/CSV files & unpivot" | `excel-power-query-etl-and-m-code` | `excel-data-cleaning-and-tables` |
| "MegaStat isn't showing on Ribbon / run ANOVA or Solver" | `excel-statistics-and-megastat-addin` | `excel-charts-visuals-and-mckinsey-graphics` |
| "Fix `GetPivotData`, model >1M rows, write DAX measures" | `excel-pivot-tables-data-model-and-dax` | `excel-power-query-etl-and-m-code` |
| "Make a McKinsey radial bar, waterfall, Gantt, or speedometer gauge" | `excel-charts-visuals-and-mckinsey-graphics` | `excel-interactive-dashboards-and-micro-ux` |
| "Build an interactive KPI dashboard linked live to PowerPoint" | `excel-interactive-dashboards-and-micro-ux` | `ppt-excel-linked-charts-and-batch-decks` *(PPT repo)* |
| "Build double-entry books, POS, stock reorder alerts, or payroll" | `excel-accounting-inventory-pos-and-hr-apps` | `excel-erp-odoo-zoho-migration-and-bridge` |
| "Prepare CSV imports from Excel into Odoo, Zoho Books, Onyx, or SAP" | `excel-erp-odoo-zoho-migration-and-bridge` | `excel-data-cleaning-and-tables` |
| "Build a Google Sheet web form, `QUERY` hub, `n8n` flow, or Apps Script" | `excel-google-sheets-and-apps-script` | `excel-forms-data-entry-and-validation` |
| "Use Copilot, `=PY()`, or generate `.xlsx` workbooks with Python `openpyxl`" | `excel-ai-copilot-python-and-openpyxl` | `excel-spreadsheet-design-and-themes` |
| "Build a DCF, WACC, LBO, SaaS ARR, Trading Comps, or 3-statement forecast model" | `excel-financial-modeling-and-valuation` | `excel-audit-and-mcp-workbook-control` |
| "Audit an existing workbook for buried hardcodes/errors or wire an Excel MCP server" | `excel-audit-and-mcp-workbook-control` | `excel-ai-copilot-python-and-openpyxl` |
| "Add macros or micro-interactions inside PowerPoint (`.pptm`)" | `ppt-vba-macros-and-micro-interactions` *(PPT repo)* | `excel-vba-core-and-error-handling` |
