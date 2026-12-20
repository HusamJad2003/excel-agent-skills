# Excel Agent Skills (`v1.6.1`) — 28 Standalone AI Skills for Company Interfaces, Color/Typography, Alerts, Accounting/GL, Data Entry Ops, Macros, Power Query, BI, ERP & Google Sheets

**An open-source, standalone pure-English library of 28 Excel, Spreadsheet & Automation AI Agent Skills (`1` Master Studio Orchestrator + `27` Granular Specialist Skills) across 5 domains** — distilled from **`17,160` unique YouTube videos (`4,663.4` hours · `1.31B` views)** (expanded to **`16,741` pure Excel videos / `22,742` unique union** in `v1.1`!) and **`120` local training MP4s (`2.84 GB`)**, backed by **`148` curated practical ideas (`EX-001`–`EX-148`)**, **`4` copy-ready VBA `.bas` template modules + Office Script `ExportAlertsToJson.ts` + `apply_corporate_theme_xml.py`**, **2 live Excel-verified workbooks** (`7`-tab App Shell + `13`-tab Advanced Pro Mastery System with `0` errors), and **illustrated English & Arabic RTL PDF guides**.

> **Engineered for Antigravity, Claude Code, OpenAI Codex, Cursor, GitHub Copilot, and any `SKILL.md`-compatible agent** — enforces a **STOP-and-Ask 10-Dimension Company Discovery Hard Gate** before building any workbook, runs a **Native `/swarm` 6-role team** (plus Mode B sequential fallback), **works natively in any language worldwide (LTR · RTL · CJK · BiDi)**, and keeps idle startup across all 28 skills to **`1,114` est. tokens** (`1,040` YAML-payload-only) — or just **`36` tokens (`34` payload-only)** with `-Lean`!

[![28 Excel Skills](https://img.shields.io/badge/Excel%20Skills-28%20(1%20Orchestrator%20%2B%2027)-185C37?style=flat-square)](#what-is-new-in-excel-v161)
[![Release v1.6.1](https://img.shields.io/badge/Release-v1.6.1%20Standalone-059669?style=flat-square)](#what-is-new-in-excel-v161)
[![Mandatory EN Guide PDF](https://img.shields.io/badge/Mandatory%20EN%20PDF-14p%20v1.6%20(3.69%20MB)-059669?style=flat-square)](#mandatory-english--arabic-rtl-guide-pdfs)
[![Arabic RTL Guide PDF](https://img.shields.io/badge/Arabic%20RTL%20PDF-8p%20v1.6%20(2.57%20MB)-0F766E?style=flat-square)](#mandatory-english--arabic-rtl-guide-pdfs)
[![22,742 Videos + 120 MP4s](https://img.shields.io/badge/Distilled%20From-22%2C742%20Videos%20(16.7K%20Excel)-2563EB?style=flat-square)](#origin--evidence-base-17160-videos--120-local-mp4s)
[![4 VBA Modules](https://img.shields.io/badge/VBA%20Modules-4%20ASCII%2FChrW%20.bas%20Files-BE123C?style=flat-square)](#reusable-vba-template-modules-templatesvba_modules)
[![Startup Tokens](https://img.shields.io/badge/Startup%20Tokens-1%2C114%20tok%20%7C%20-Lean%3A%2036-16A34A?style=flat-square)](docs/guides/TOKEN_BUDGET_AND_BENCHMARKS.md)
[![Native /swarm 6-Role](https://img.shields.io/badge/Swarm-6--Role%20Native%20%2F%20Sequential-4F46E5?style=flat-square)](docs/guides/PORTABLE_SWARM_PROTOCOL.md)
[![MIT License](https://img.shields.io/badge/License-MIT-64748B?style=flat-square)](LICENSE)

---

## What Is New in Excel `v1.6.1` (Dark-Mode Accessibility, Corporate Theme XML Swapper & Office Script Alerts Exporter)

- **New Office Script Template ([`templates/office_scripts/ExportAlertsToJson.ts`](templates/office_scripts/ExportAlertsToJson.ts)):** Zero-secret TypeScript Office Script (Excel on the Web + Power Automate) reading overdue/actionable rows from `tbl_AR`/`tblAlerts` (or `Alerts` worksheet fallback), classifying `CRITICAL`/`HIGH`/`MEDIUM`/`INFO` severity, capping payload size (`maxAlerts`), and returning typed JSON + `markdownSummary` ready for Teams/Outlook/Slack flows (`node` TypeScript strip + parse verified). Linked in both `excel-office-scripts-and-power-automate` references!
- **New Python Theme Swapper ([`templates/python/apply_corporate_theme_xml.py`](templates/python/apply_corporate_theme_xml.py)):** Standard-library OOXML tool swapping the 12-slot `<a:clrScheme>` inside `xl/theme/theme1.xml` (preserving `fontScheme`, `fmtScheme`, VBA macros, charts, slicers & PivotTables) with 5 built-in presets (`executive_emerald`, `corporate_navy`, `wall_street_slate`, `dark_cockpit`, `okabe_ito_a11y`), JSON/CLI overrides, and ZIP+XML validation (`py_compile` + temp `.xlsx` round-trip verified!).
- **Deepened [`excel-color-theory-and-palettes`](skills/excel-color-theory-and-palettes/SKILL.md) (`14.1 KB` → `17.9 KB` refs):** Added Section 8 **Dark-Mode Cockpit WCAG 2.2 Accessibility Pairs** (verified contrast ratios for `#0B1120`/`#111827`, button-ink & print-safe guardrails) and Section 9 `apply_corporate_theme_xml.py` rebranding playbook.
- **Zero Startup Token Growth:** All 28 YAML headers stay flat at **`1,114` est. tokens** (`1,040` payload-only; `-Lean`: **`36`**), `642,676` B under `skills/` (`145,852` `c/4` on-demand refs).

## What Was Added in Excel `v1.6` (Academic Error Studies, FAST/ICAEW, `2026` Google Sheets Quotas & Open-Source Projects!)

*Full research dossier: [`docs/research/excel-gsheets-studies-and-oss-projects.md`](docs/research/excel-gsheets-studies-and-oss-projects.md) — synthesizing peer-reviewed studies (**Panko**, **Powell-Baker-Lawson**, **EuSpRIG**, **Barchard & Pace 2011**), **ICAEW Twenty Principles**, **FAST Standard**, **2024–2026 Excel & Google Sheets ceilings**, and **verified GitHub engines & production Apps Script repos**.*

- **[`excel-google-sheets-and-apps-script`](skills/excel-google-sheets-and-apps-script/SKILL.md):** Updated to **`20M`-cell** 2026 ceiling (doubled from `10M`!), exact Apps Script quotas (`6m` / `30s` / `90m vs 6h` / `300 rpm` Sheets API / `10 MB` `IMPORTRANGE`), **`LockService.getScriptLock()`** safe-append code, and **5 real OSS GitHub business apps** (`rameezscripts` 21-module ERP, `wannabeweb3guy`, `samuelgursky`, `touhidulislam1999`, `Brmanzo`).
- **[`excel-audit-and-mcp-workbook-control`](skills/excel-audit-and-mcp-workbook-control/SKILL.md):** Added **Panko (`94%`) / Powell-Baker-Lawson (`0.9%–1.8%` CER)** empirical evidence, 4 **EuSpRIG** disaster gates (*London Whale*, *Reinhart & Rogoff*, *PHE `.xls` 65K truncation*, *MI5*), and the **ICAEW 8-check audit sign-off**.
- **[`excel-financial-modeling-and-valuation`](skills/excel-financial-modeling-and-valuation/SKILL.md):** Added **FAST Standard** rules (`Flexible / Appropriate / Structured / Transparent`), `Circ_Breaker` toggle & sign-convention banner.
- **[`excel-formulas-dynamic-arrays-and-lambda`](skills/excel-formulas-dynamic-arrays-and-lambda/SKILL.md):** Added **2024–2026 `GROUPBY`, `PIVOTBY`, `PERCENTOF`, `TRIMRANGE` (`.:.`), `REGEX*`, `=PY()`** compatibility guard (`#NAME?` safety rule!).
- **[`excel-ai-copilot-python-and-openpyxl`](skills/excel-ai-copilot-python-and-openpyxl/SKILL.md):** Added open-source engine selector (**`Univer`**, **`SheetJS`**, **`ExcelJS`**, **`openpyxl`**, **`XlsxWriter`**, **`xlwings`**, **`gspread`**, **`ClosedXML`**).
- **[`excel-data-entry-operations-and-qa`](skills/excel-data-entry-operations-and-qa/SKILL.md):** Added human error-rate research (`0.5%–4%` single entry, `~0.8%` visual-check failure, **`<=0.01%` DDE**) + 3-check Batch Gate.
- **[`excel-spreadsheet-design-and-themes`](skills/excel-spreadsheet-design-and-themes/SKILL.md)** & **[`excel-corporate-accounting-and-gl`](skills/excel-corporate-accounting-and-gl/SKILL.md):** Added 7-layer **FAST/ICAEW** tab-color taxonomy, period-lock date guard, `Dr=Cr` close gate & 4 sub-ledger tie-outs.
- **Production Google Sheets + Apps Script Starter ([`templates/google_sheets_apps_script/Code.gs`](templates/google_sheets_apps_script/Code.gs)):** Dual-platform counterpart to our `.xlsm` wholesale cash-control template — `LockService`, blind shift counting, bank-transfer separation, static timestamps, period locking, Drive PDF export, idempotent daily digest & fail-closed `doPost` endpoint (`node vm.Script` syntax-verified!).
- **Both `v1.6` PDFs & overview diagrams rebuilt:** [`Excel_Agent_Skills_Complete_Guide_EN.pdf`](docs/Excel_Agent_Skills_Complete_Guide_EN.pdf) (`14p`, `3.69 MB`, `77` links), [`Excel_Skills_Guide_AR.pdf`](docs/Excel_Skills_Guide_AR.pdf) (`8p`, `2.57 MB`, `49` links), [`architecture_5_domains.png`](docs/assets/overview/architecture_5_domains.png), and [`token_budget_breakdown.png`](docs/assets/overview/token_budget_breakdown.png).
- **Zero Startup Token Growth:** All 28 YAML headers remain flat at **`1,114` est. tokens** (`-Lean`: **`36`**)!

## What Was Added in Excel `v1.5` (Top-500 Video Chapter Mining Across `22,742` Videos!)

*Mined **`5,417` official timestamped chapter headings** from **`500` top EN/AR videos** (`481` with `>=3` chapters, `96.2%`) stratified across **27 specialist skill buckets** — documented transparently in [`docs/research/top-500-video-chapters-synthesis.md`](docs/research/top-500-video-chapters-synthesis.md) (metadata & chapters only; zero third-party captions scraped).*

- **3× Expansion of the 3 Thinnest Skills (every single one of the 28 skills now holds `14.1–30.8 KB` of unabridged references!):**
  - **`#27` [`excel-typography-fonts-and-cell-styling`](skills/excel-typography-fonts-and-cell-styling/SKILL.md)** (`5.8 KB` → **`16.5 KB`**): `40K`-row Custom Format vs CF benchmark (`tGY70sdpaLc`), `25` copy-ready Custom Formats (`[Color10]`, `▲/▼`, `₪`, `M/K`, zero suppression, conditional alerts), M365 vs Form Control Checkboxes (`Jj1iJSnXEG8`), `SmartAutoFitSheet` VBA + `openpyxl` width/height estimator, BiDi punctuation hygiene.
  - **`#28` [`excel-alerts-notifications-and-reminders`](skills/excel-alerts-notifications-and-reminders/SKILL.md)** (`6.4 KB` → **`16.1 KB`**): No-VBA one-formula `HYPERLINK("mailto:...")` sender w/ `ENCODEURL` & 255-char caveat (`WBHKxZUYn34`), Power Query **Outlook Exchange** inbound monitoring (`apBglZR9W60`), HTML digest table builder + multi-account sender binding, Teams/Slack/Telegram JSON payloads & idempotency `sys_AlertLog`.
  - **`#26` [`excel-color-theory-and-palettes`](skills/excel-color-theory-and-palettes/SKILL.md)** (`7.2 KB` → **`14.1 KB`**): Copy-ready 12-slot `theme1.xml`, pure-Excel **WCAG 2.2 Contrast Ratio `LET/LAMBDA` calculator**, CF Test-Grid rule & `8` production CF formulas (`XHT4paRaY4g`, `fVut66RTIWQ`), **`SumColor` anti-pattern warning** (`OrAvtXI8zVw`), and `ApplyCorporateThemeToSheet` VBA switcher.
- **Tier-2 Video-Mined Playbooks (`+5` Core Specialist Skills Upgraded):**
  - **`pivot-tables-data-model-and-dax`:** `Show Report Filter Pages`, PQ `Append` vs Star Schema decision tree (`Yv7QBZXEDDc`), and Disconnected Slicer `SWITCH/SELECTEDVALUE` KPI Switcher (`Q3YY1Ue9j-k`).
  - **`charts-visuals-and-mckinsey-graphics`:** Rounded Pictogram Bar + Scatter-Icon tracker (`8g9DK5noi1s`), Total-row exclusion (`eHtZrIb0oWY`), and Speedometer/Gauge critique vs Bullet Charts (`-uONzlicrnU`).
  - **`interactive-dashboards-and-micro-ux`:** `Group Box` + Option Button `SWITCH/FILTER/SORT` chart switcher (`oSTgFUiRDGI`) and conditional-visibility form fields (`qABzZRI4mEY`).
  - **`data-cleaning-and-tables`:** 10-step non-PQ triage checklist (`e0TfIbZXPeA`) + self-expanding `Ctrl+T` dropdowns (`INDIRECT` trap & Defined Name fix, `FRiFfKb_B_A`).
  - **`statistics-and-megastat-addin`:** `Goal Seek` vs `Solver` matrix (`dRm5MEoA3OI`), seasonal `FORECAST.ETS` + `SMAPE` (`j22tLUQQDh4`), and Histogram bin width + overflow/underflow bins (`_nUhGuWkSzE`).
- **Zero Startup Token Growth:** All 28 YAML headers stayed flat at **`1,114` est. tokens** (`-Lean`: **`36`**)!

## What Was Added in Excel `v1.4` (Real-World POS / Print / UI Anti-Defect Guards)

*Distilled from live chapter audits of `17` top POS, Dashboard, Inventory & Printing videos (e.g., `Excel For Freelancers` POS `9.3M` `C-jw10s8esw`, Touchscreen POS `1.5M` `1xyvioUP8Ls`, `Deepak EduWorld` Interactive Dashboard `1.1M` `n-y432o5C9o`, `المجلة الثقافية` 1-page Print `1.1M` `ffwSNRrjT_0`, `Chester Tugwell` Labels `565K` `O9IOY7-BKdE`) and verified by fixing every defect in a live 18-sheet wholesale cash-control `.xlsm`:*

- **[`excel-printing-pdf-and-page-setup`](skills/excel-printing-pdf-and-page-setup/SKILL.md):** Added **Section 6** in `page-setup-scaling-and-multisheet-printing.md` (**`>=70%` print readability floor**, `58mm`/`80mm` continuous thermal roll specs with `fitToHeight=0`, Barcode/Shipping Labels, Watermarks, BiDi-safe Arabic vouchers/signatures) + **Section 5** in `batch-pdf-export-and-vba-automation.md` (`PrintSheetToNamedPrinter` + `FindPrinterLike` VBA via `WScript.Network` with safe default-printer restore).
- **[`excel-company-interface-app-shell`](skills/excel-company-interface-app-shell/SKILL.md):** Hard-banned `Arabic / English` slash clutter on active UI, wall-of-text password dumps on `Home`, and exposing `Expected_Cash` in `BLIND` mode; enforced `Counted_Cash = SUM(denom*qty)`, clickable `HYPERLINK` alert rows, and RTL sidebar gutter padding.
- **[`excel-charts-visuals-and-mckinsey-graphics`](skills/excel-charts-visuals-and-mckinsey-graphics/SKILL.md):** Added negative-bar category axis rule (`Axes(xlCategory).TickLabelPosition = xlLow` `-4134`), single-language legends, and empirically tested Doughnut `holeSize 38–50%` so percentage labels stay squarely inside wedges.

## What Was Added in Excel `v1.3` (`+3` Skills → **28 Total / 56 Refs**)

- **`#26` [`excel-color-theory-and-palettes`](skills/excel-color-theory-and-palettes/SKILL.md)** — `60-30-10` spreadsheet balance, **10 ready-to-use industry HEX palettes**, WCAG 2.2 AA/AAA contrast pairs, Okabe–Ito colorblind-safe chart series, institutional finance color code, 12-slot `theme1.xml`, pastel heatmaps/Data Bars, print-safe grayscale inks & VBA `HexToRgbLong`.
- **`#27` [`excel-typography-fonts-and-cell-styling`](skills/excel-typography-fonts-and-cell-styling/SKILL.md)** — Cross-platform LTR/Arabic RTL/CJK/Indic font pairings, modular pt type scale, `###`-free width & row-height formulas, border restraint (no `All Borders`), 6 reusable custom Cell Styles & master 4-section Custom Number Format grammar.
- **`#28` [`excel-alerts-notifications-and-reminders`](skills/excel-alerts-notifications-and-reminders/SKILL.md)** — No-VBA Notification Bell `🔔 (N)` & `Alerts` priority queue (overdue AR/AP, low stock, `30/15/7/EXPIRED` docs, unbalanced journals, `HYPERLINK` jumps), non-blocking UserForm `ShowAlertToast` + `OnTime` cleanup, draft-first **Outlook COM** daily digest & zero-hardcoded-token `Teams`/`Slack`/`Telegram`/WhatsApp webhook bridge.
- **Both `v1.3` PDFs & overview diagrams rebuilt:** [`architecture_5_domains.png`](docs/assets/overview/architecture_5_domains.png), [`token_budget_breakdown.png`](docs/assets/overview/token_budget_breakdown.png), [`Excel_Agent_Skills_Complete_Guide_EN.pdf`](docs/Excel_Agent_Skills_Complete_Guide_EN.pdf) (`14p`, `3.68 MB`, `77` links), and [`Excel_Skills_Guide_AR.pdf`](docs/Excel_Skills_Guide_AR.pdf) (`8p`, `2.57 MB`, `49` links) — covering all **28 skills**, `#26/#27/#28` spotlight, **10-Dim Discovery Gate**, **8 live renders of the 13-tab `Excel_Advanced_Pro_Mastery_System.xlsx`**, and `16,741` pure-Excel / `22,742` union corpus.

## What Was Added in Excel `v1.2`

- **25 Standalone Skills (`+2` dedicated operational skills, Domain 5 = `8` skills):**
  - **`#24` [`excel-corporate-accounting-and-gl`](skills/excel-corporate-accounting-and-gl/SKILL.md)** — Full Chart of Accounts (`1xxx–5xxx`), Double-Entry GL, Trial Balance (Unadjusted/Adjusted/Post-Closing), P&L, Balance Sheet (`A=L+E`), Indirect Cash Flow, Month-End Close, VAT/e-invoicing (`ZATCA`/`ETA`/`EU`), AR/AP Aging, Bank Recon, Fixed Assets (`SLN`/`DDB`/`SYD`), Payroll & End-of-Service Benefit (`EOSB`).
  - **`#25` [`excel-data-entry-operations-and-qa`](skills/excel-data-entry-operations-and-qa/SKILL.md)** — High-speed keyboard clerk workflows, Append-Only Staging Table (`Raw → Clean → Validate → Post`), `@` Text lock for 14+ digit IDs/IBAN/Barcodes, Arabic-normalized duplicate queue, Exception Quarantine, immutable audit trail & operator throughput SLA KPIs.
- **STOP-and-Ask 10-Dimension Company Discovery Hard Gate:** Enforced in [`AGENTS.md`](AGENTS.md), [`excel-studio-orchestrator`](skills/excel-studio-orchestrator/SKILL.md), and [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md) — agents must interview the user across 10 company dimensions (with ready **English AND Arabic** templates + **8 Sector Presets**) before building any workbook (skippable only on explicit *"use defaults / just build it"*).
- **Native `/swarm` 6-Role Team:** [`PORTABLE_SWARM_PROTOCOL.md`](docs/guides/PORTABLE_SWARM_PROTOCOL.md) defines `orchestrator/intake`, `accounting`, `data-entry`, `ui-shell-vba`, `formulas-bi`, and `qa-verifier` (plus Mode B sequential handoff for single-agent tools).

---

## Mandatory English & Arabic RTL Guide PDFs

> **REQUIRED CORE DELIVERABLE:** **[`docs/Excel_Agent_Skills_Complete_Guide_EN.pdf`](docs/Excel_Agent_Skills_Complete_Guide_EN.pdf)** (**`14`-page Excel `v1.6` Light Editorial Edition**, `3.69 MB`, `13` TOC bookmarks, `77` clickable links) is a **mandatory companion manual** installed beside these **28 skills** — covering the 5-domain architecture, 28-skill token budget chart, `#26/#27/#28` spotlight, **5,417 mined chapters**, **Panko/EuSpRIG/ICAEW/FAST**, **2026 Google Sheets `20M` quotas & `Code.gs`**, 10-Dim Discovery Gate, Native `/swarm`, wireframe, 4 VBA `.bas` modules, **all 8 live renders of the 13-tab `Excel_Advanced_Pro_Mastery_System.xlsx`**, 7-tab App-Shell showcase, `16,741` pure-Excel corpus, ecosystem comparison & install.
>
> - **Arabic RTL Companion Guide:** **[`docs/Excel_Skills_Guide_AR.pdf`](docs/Excel_Skills_Guide_AR.pdf)** (**`8`-page Excel `v1.6` Native RTL Edition**, `2.57 MB`, `8` Arabic TOC bookmarks, `49` clickable links) — built via Chromium `dir="rtl"` + `Segoe UI` so Arabic shaping and BiDi are 100% native and connected.
> - **Automatic enforcement:** Both [`scripts/install-skills.ps1`](scripts/install-skills.ps1) and [`scripts/install-skills.sh`](scripts/install-skills.sh) automatically copy `Excel_Agent_Skills_Complete_Guide_EN.pdf` beside installed skill folders, validate `%PDF-` header + size `>10 KB`, and fail loudly if missing or corrupted.
> - **Direct HTTPS fallback:** [`https://raw.githubusercontent.com/HusamJad2003/excel-agent-skills/main/docs/Excel_Agent_Skills_Complete_Guide_EN.pdf`](https://raw.githubusercontent.com/HusamJad2003/excel-agent-skills/main/docs/Excel_Agent_Skills_Complete_Guide_EN.pdf)
> - **Agent policy file:** See [`AGENTS.md`](AGENTS.md) (`284` est. tokens — `<350` target).

---

## Origin & Evidence Base (`17,160` Videos + `120` Local MP4s)

This repository distills a verified, zero-duplicate research library into **28 modular `SKILL.md` skills** and **`56` unabridged `references/*.md` runbooks** (`637,195` bytes under `skills/`):

- **`12,426` Excel & Google Sheets videos** (`3,017.7` hours) — covering Company UI shells, Macros/VBA/UserForms, Office Scripts, Power Query, Pivot/DAX, Charts, Statistics/MegaStat, Google Sheets, Apps Script, Copilot & Python in Excel.
- **`4,734` ERP, Odoo, Zoho, Accounting & Data Entry videos** (`1,645.7` hours) — zero overlap across catalogs (**`17,160` unique videos · `4,663.4` total hours · `1,305,020,101` views · `17,031,550` likes · `12,411` EN / `4,749` AR**).
- **`120` local training MP4 courses** (`2.84 GB` across `erp/`, `odoo/`, `zoho/`, `محاسبة/`).
- **`148` curated practical ideas & apps (`EX-001`–`EX-148`)** in [`EXCEL_IDEAS_ENCYCLOPEDIA.md`](docs/guides/EXCEL_IDEAS_ENCYCLOPEDIA.md), plus **99 verified YouTube URLs** distilled in [`excel-video-library-distillation.md`](docs/research/excel-video-library-distillation.md).
- **Competitive Gap Closure (`#22`–`#25`):** Added institutional Financial Modeling (DCF/LBO/3-statement/SaaS/Comps), Forensic Audit + Excel MCP server control (`haris-musa`, `negokaz`, `xlwings`, `OfficeCLI`), full Corporate Accounting/GL (`#24`), and Data Entry Ops & QA (`#25`) — see [`comprehensive-excel-ecosystem-and-local-inventory.md`](docs/research/comprehensive-excel-ecosystem-and-local-inventory.md).

---

## 5-Domain Architecture & Standalone `v1.3` Token Footprint

![5-Domain Architecture: 1 Master Orchestrator + 27 Specialist Skills](docs/assets/overview/architecture_5_domains.png)
*Light editorial architecture diagram rendered via Chromium HTML/SVG (`v1.3`). See [`docs/guides/SKILLS_ARCHITECTURE_MATRIX.md`](docs/guides/SKILLS_ARCHITECTURE_MATRIX.md) for end-to-end workflows and cross-skill handoffs.*

![Excel v1.3 Startup and Active Token Footprint Across All 28 Skills](docs/assets/overview/token_budget_breakdown.png)
*Measured directly from `skills/*/SKILL.md` & `references/*.md`. Startup inclusive of `---` delimiters is **`1,114`** (`1,040` YAML-payload-only), or **`36`** (`34` payload-only) in `-Lean` mode. Full 28-skill table in [`docs/guides/TOKEN_BUDGET_AND_BENCHMARKS.md`](docs/guides/TOKEN_BUDGET_AND_BENCHMARKS.md).*

| Layer / Scenario | `chars/4` (incl. `---`) | YAML-payload-only | `words×1.33` | Files |
| :--- | ---: | ---: | ---: | ---: |
| **Startup (`-Lean` Orchestrator Only)** | **`36`** | **`34`** | **`23`** | `1` header |
| **Startup Discovery (All 28 YAML Headers)** | **`1,114`** | **`1,040`** | **`665`** | `28` headers |
| **All Active (`fm + body` sum)** | **`12,792`** | — | **`7,461`** | `28` `SKILL.md` |
| **Avg 1-Skill Active Load** | **`457`** | — | **`266`** | `1` skill |
| **On-Demand `references/`** *(loaded 1 at a time)* | **`145,852`** | — | **`105,885`** | `56` `.md` files |
| **Reusable VBA Templates (`templates/vba_modules/`)** | **`15,266`** | — | **`8,248`** | `4` `.bas` files |
| **Companion `AGENTS.md`** | **`284`** | — | **`161`** | `1` file |

---

## Live Excel Company Interface Showcase (`7` Tabs · `0` Formula Errors)

Download & open **[`templates/Excel_Company_Interface_Showcase.xlsx`](templates/Excel_Company_Interface_Showcase.xlsx)** (`73,263` B) — verified via **Microsoft Excel 16.0 COM (`CalculateFullRebuild`)** with **`TOTAL ERRORS: 0`** (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, `#CALC!`), `showGridLines=False` on all UI tabs, clean `A4 Landscape` 1-page Print Areas, and **zero orphaned `EXCEL.EXE` processes**.

### Dual-Mode App Shell Wireframe (LTR ↔ Native Arabic RTL)
![Company Interface App Shell Wireframe — LTR vs Arabic RTL](docs/assets/overview/company_interface_wireframe.png)

### Actual Rendered Sheets from Microsoft Excel (`docs/assets/sheets/`)

| 01 · Home Launchpad (Company Interface App Shell) | 02 · Executive Performance Dashboard (`3` Native Charts) |
| :---: | :---: |
| ![Home Launchpad](docs/assets/sheets/sheet_01_home.png) | ![Executive Dashboard](docs/assets/sheets/sheet_02_dashboard.png) |
| Dark navy sidebar navigation, live KPI hero tiles, Quick Launch cards & dual No-VBA / VBA Kiosk status | Monthly Revenue vs Profit, Regional Bar Chart, Expense Doughnut & conditional-formatted scorecard |
| **03 · Data Entry Operator Console** | **04 · Automated Stock & Inventory Control** |
| ![Data Entry Console](docs/assets/sheets/sheet_03_data_entry.png) | ![Inventory Control](docs/assets/sheets/sheet_04_inventory.png) |
| Unlocked input cells, Data Validation dropdowns, staging preview & `modCRUDAndSearch.bas` instructions | `Available = InHand - Sold`, live `REORDER` / `OK` status & red conditional formatting alerts (`6 LOW STOCK`) |
| **05 · Accounting & Double-Entry GL** | **06 · Native Arabic RTL Interface (`rightToLeft = True`)** |
| ![Accounting & Double-Entry GL](docs/assets/sheets/sheet_05_accounting.png) | ![Arabic RTL Interface](docs/assets/sheets/sheet_06_arabic_rtl.png) |
| Chart of Accounts, Journal (`Dr $253,200 = Cr $253,200 · BALANCED`) & mini Income Statement | Dark sidebar mirrored cleanly to the **RIGHT**, Arabic KPIs & `إعادة طلب / متوفر` live alerts |

*(Full 48-row ledger powering all formulas dynamically: [`sheet_07_transactions.png`](docs/assets/sheets/sheet_07_transactions.png).)*

---

## Reusable Automation Templates (`templates/`)

All **4** production `.bas` VBA modules (`1,565` lines · `62,624` bytes · `40` unique public procs/consts) are **100% pure ASCII** (CRLF, zero BOM, `Option Explicit`, `On Error GoTo ErrHandler`, zero unguarded `On Error Resume Next`, `ChrW` Unicode Arabic helpers) — paired with cloud TypeScript & Python helpers:

| Template | Type | Key Production Capabilities |
| :--- | :---: | :--- |
| **[`modErrorAndSpeed.bas`](templates/vba_modules/modErrorAndSpeed.bas)** | VBA (`12.0 KB`) | Nest-safe speed guard (`EnterFastMode`/`ExitFastMode`), `ResetExcelStateEmergency`, `SysErrorLog`, safe `ListObject`/2D `Variant` helpers, status toast |
| **[`modCompanyUI.bas`](templates/vba_modules/modCompanyUI.bas)** | VBA (`18.5 KB`) | Safe Kiosk Mode enter/restore (`SHOW.TOOLBAR`), shared `NavigateToSheet` + active sidebar pill, `xlSheetVeryHidden` role toggle, `ApplySheetDirectionRTL`, `MirrorSidebarShapesForRTL`, `ChrW` `BuildUnicodeText`, overflow-safe salted hash helper (UX gating only) |
| **[`modCRUDAndSearch.bas`](templates/vba_modules/modCRUDAndSearch.bas)** | VBA (`17.0 KB`) | `ListObject` + `Variant` array CRUD (`GetNextTableID`, `Insert`/`Find`/`Read`/`Update`/`Delete`), 2D-safe `SearchTableRecords`, `LoadTableToListboxArray`, UTF-8 `ADODB.Stream` CSV writer |
| **[`modExportPDF.bas`](templates/vba_modules/modExportPDF.bas)** | VBA (`15.1 KB`) | `SanitizeFileName`, `EnsureOutputFolder`, timestamped paths, `PrintCommunication`-batched A4/Letter 1-page setup, sheet/receipt/multi-sheet PDF export (always ungroups!) |
| **[`ExportAlertsToJson.ts`](templates/office_scripts/ExportAlertsToJson.ts)** | Office Script | Excel on the Web + Power Automate overdue-alerts exporter (`tbl_AR`/`tblAlerts`/`Alerts` → typed JSON + `markdownSummary`, severity ranking, zero secrets) |
| **[`apply_corporate_theme_xml.py`](templates/python/apply_corporate_theme_xml.py)** | Python (stdlib) | Safe 12-slot `<a:clrScheme>` swapper inside `xl/theme/theme1.xml` (5 presets + JSON/CLI overrides, preserves macros/charts/slicers, ZIP+XML validated) |
| **[`Code.gs`](templates/google_sheets_apps_script/Code.gs)** | Apps Script | Dual-platform Google Sheets counterpart (`LockService`, blind shift counting, period locking, Drive PDF export, idempotent digest, fail-closed `doPost`) |

### Cross-Repository PowerPoint Macro & Micro-Interaction Coverage (`Skill #27`)
Our sister repository **[`HusamJad2003/powerpoint-agent-skills`](https://github.com/HusamJad2003/powerpoint-agent-skills)** also includes a dedicated **Skill #27 (`ppt-vba-macros-and-micro-interactions`)** covering both meanings of Arabic *"الميكرو"* (**Macros/VBA** `.pptm`, Trust Center, `customUI14.xml`, `WithEvents`, Excel↔PPT bridge, Arabic `ChrW$` + **Micro-interactions** `90%` press, hover zoom, live RTL progress bars, `DoEvents` timers, and `modQuizEngine`).

---

## Works in Any Language · 10-Dim Discovery Gate · Native `/swarm`

- **Universal Script, Locale & Hard STOP Gate:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md) — LTR/RTL/CJK/Indic/BiDi rules, `,` vs `;` formula safety (never `.FormulaLocal`), `DisplayRightToLeft`, `A4` vs `Letter`, UTF-8 BOM vs no-BOM CSV rules, `NETWORKDAYS.INTL`, `ChrW` VBA, **10-Dimension STOP-and-Ask Company Discovery Hard Gate**, and Anti-AI-Slop Craft Gate.
- **Native `/swarm` 6-Role Team & Sequential Fallback:** [`PORTABLE_SWARM_PROTOCOL.md`](docs/guides/PORTABLE_SWARM_PROTOCOL.md) — Mode A parallel `/swarm` (`orchestrator/intake`, `accounting`, `data-entry`, `ui-shell-vba`, `formulas-bi`, `qa-verifier`) + Mode B sequential handoff (`<150`-token `[SWARM-STATE v1]` block).

| Resource | Description |
| :--- | :--- |
| **[Mandatory EN Guide PDF (`REQUIRED`)](docs/Excel_Agent_Skills_Complete_Guide_EN.pdf)** | `14`p illustrated `v1.3` manual (`3.68 MB`, `77` links, `13` bookmarks) |
| **[Arabic RTL Companion Guide PDF](docs/Excel_Skills_Guide_AR.pdf)** | `8`p native RTL shaped Arabic `v1.3` guide (`2.57 MB`, `49` links, `8` bookmarks) |
| **[Research Catalogs & URL Lists (`22,742` Union)](data/research_catalogs/README.md)** | Full CSV catalogs, plain YouTube URL lists, NotebookLM `.docx` & analysis reports |
| **[Company Interface UI Blueprint](docs/guides/COMPANY_INTERFACE_UI_BLUEPRINT.md)** | 3-zone LTR/RTL shell wireframes, RBAC, palettes, No-VBA vs VBA toggle |
| **[Excel Ideas Encyclopedia (`148` Entries)](docs/guides/EXCEL_IDEAS_ENCYCLOPEDIA.md)** | Curated `EX-001`–`EX-148` catalog mapped across skills |
| **[Skills Architecture Matrix](docs/guides/SKILLS_ARCHITECTURE_MATRIX.md)** | 5-domain Mermaid diagram, workflows & decision table |
| **[Token Budget & Benchmarks](docs/guides/TOKEN_BUDGET_AND_BENCHMARKS.md)** | Exact 28-skill `chars/4`, payload-only & `words×1.33` tables + repro script |
| **[Ecosystem Comparison](docs/guides/ECOSYSTEM_COMPARISON.md)** | Objective comparison vs `anthropics/skills`, `financial-services`, `OfficeCLI`, Excel MCP servers |
| **[Video Library Distillation](docs/research/excel-video-library-distillation.md)** | `17,160` videos + `120` MP4s (`99` verified YouTube URLs) |
| **[Company UI & Macro Patterns](docs/research/excel-company-ui-and-macro-patterns.md)** | `SHOW.TOOLBAR`, `customUI14.xml`, `xlSheetVeryHidden`, Office Scripts vs VBA, RTL |
| **[Comprehensive Local + Web Inventory](docs/research/comprehensive-excel-ecosystem-and-local-inventory.md)** | Workspace audit, un-crawled channels, GitHub skills & MCP gap analysis |
| **[GitHub Publishing Checklist](docs/guides/GITHUB_PUBLISHING_CHECKLIST.md)** | SEO metadata, topics, pre-push verification & release commands |

---

## Complete 28 Excel Skills Catalog

> **`Startup`** = YAML header tokens (`chars/4`, incl. `---`; **`1,114`** total, or **`36`** in `-Lean`) | **`Active`** = `Startup + SKILL.md` body (`chars/4`; avg **`451`**). All **`56` `references/*.md`** load strictly on demand.

### Master Studio Orchestrator (`1 Skill`)
| # | Skill | Startup | Active | Expert Summary & Reference Links |
| :-: | :--- | ---: | ---: | :--- |
| **1** | [`excel-studio-orchestrator`](skills/excel-studio-orchestrator/SKILL.md) | `36` | `724` | **STOP-and-Ask 10-Dim Company Discovery Hard Gate**, EN/AR interview templates, 8 Sector Presets, locale/RTL/`,`-vs-`;` lock, routes all **27** specialists, Native `/swarm` & mandatory EN PDF. [Intake](skills/excel-studio-orchestrator/references/master-intake-and-routing-matrix.md) · [Locales](skills/excel-studio-orchestrator/references/global-locale-rtl-and-separator-matrix.md) |

### Domain 1: Company UI, Color, Typography & Core Craft (`7 Skills`)
| # | Skill | Startup | Active | Expert Summary & Reference Links |
| :-: | :--- | ---: | ---: | :--- |
| **2** | [`excel-company-interface-app-shell`](skills/excel-company-interface-app-shell/SKILL.md) | `40` | `486` | **FLAGSHIP.** Desktop-app shell in Excel: Splash/Login, dark/light sidebar mirrored for RTL, hidden Ribbon/tabs kiosk mode, `xlSheetVeryHidden` roles, No-VBA & VBA modes, safe restore. [Shell](skills/excel-company-interface-app-shell/references/app-shell-architecture-and-no-vba-sidebar.md) · [Kiosk](skills/excel-company-interface-app-shell/references/kiosk-mode-role-security-and-restore-macros.md) |
| **3** | [`excel-color-theory-and-palettes`](skills/excel-color-theory-and-palettes/SKILL.md) | `38` | `471` | **NEW `v1.3`.** `60-30-10`, **10 industry HEX palettes**, WCAG 2.2 AA/AAA contrast, Okabe-Ito chart series, finance color code, 12-slot `theme1.xml`, pastel heatmaps & print-safe inks. [Palettes](skills/excel-color-theory-and-palettes/references/palettes-wcag-and-brand-themes.md) · [Print/RGB](skills/excel-color-theory-and-palettes/references/conditional-color-scales-and-print-safe-inks.md) |
| **4** | [`excel-typography-fonts-and-cell-styling`](skills/excel-typography-fonts-and-cell-styling/SKILL.md) | `41` | `488` | **NEW `v1.3`.** Cross-platform LTR/Arabic RTL/CJK/Indic font pairings, modular pt scale, `###`-free sizing, border restraint, 6 custom Cell Styles & 4-section number format grammar. [Fonts](skills/excel-typography-fonts-and-cell-styling/references/font-pairings-rtl-cjk-and-scales.md) · [Styles](skills/excel-typography-fonts-and-cell-styling/references/borders-number-formats-and-cell-styles.md) |
| **5** | [`excel-ribbon-buttons-and-shortcuts`](skills/excel-ribbon-buttons-and-shortcuts/SKILL.md) | `40` | `438` | Official M365 Ribbon paths, 45+ Win/Mac shortcuts, QAT, `customUI14.xml` custom ribbons & RTL KeyTips. [Atlas](skills/excel-ribbon-buttons-and-shortcuts/references/master-ribbon-paths-and-shortcuts-atlas.md) · [XML](skills/excel-ribbon-buttons-and-shortcuts/references/custom-ribbon-xml-customui14.md) |
| **6** | [`excel-spreadsheet-design-and-themes`](skills/excel-spreadsheet-design-and-themes/SKILL.md) | `41` | `478` | 3-tier color tokens, 60-30-10, WCAG contrast, colorblind-safe, script-safe fonts, `###`-free widths, `Data`/`Calc`/`UI`/`Archive` layers & Paste Special. [Tokens](skills/excel-spreadsheet-design-and-themes/references/color-tokens-wcag-and-theme-xml.md) · [Craft](skills/excel-spreadsheet-design-and-themes/references/workbook-architecture-and-formatting-craft.md) |
| **7** | [`excel-printing-pdf-and-page-setup`](skills/excel-printing-pdf-and-page-setup/SKILL.md) | `40` | `412` | 1-page Print Area, Landscape/Portrait, `Print Titles`, `Ungroup` multi-sheet guard, `A4` vs `Letter` & batch PDF export. [Setup](skills/excel-printing-pdf-and-page-setup/references/page-setup-scaling-and-multisheet-printing.md) · [Batch PDF](skills/excel-printing-pdf-and-page-setup/references/batch-pdf-export-and-vba-automation.md) |
| **8** | [`excel-forms-data-entry-and-validation`](skills/excel-forms-data-entry-and-validation/SKILL.md) | `41` | `433` | High-speed Data Entry forms, Form Controls, cascading dropdowns, `Combo Box`, `HYPERLINK`, Arabic HR/`DATEDIF`, barcodes & protected input sheets. [Forms](skills/excel-forms-data-entry-and-validation/references/data-entry-forms-controls-and-protection.md) · [Validation](skills/excel-forms-data-entry-and-validation/references/validation-cascading-duplicates-and-barcodes.md) |

### Domain 2: Macros, VBA, Automation & Alerts (`5 Skills` + `4 .bas` Modules)
| # | Skill | Startup | Active | Expert Summary & Reference Links |
| :-: | :--- | ---: | ---: | :--- |
| **9** | [`excel-macro-recorder-and-no-code-automation`](skills/excel-macro-recorder-and-no-code-automation/SKILL.md) | `41` | `429` | **FLAGSHIP.** Macro Recorder, Relative/Absolute refs, `PERSONAL.XLSB`, no-code transfer forms, `.xlsm` guard, Trusted Locations & MotW hygiene. [Recorder](skills/excel-macro-recorder-and-no-code-automation/references/macro-recorder-and-transfer-forms.md) · [Security](skills/excel-macro-recorder-and-no-code-automation/references/personal-xlsb-and-macro-security.md) |
| **10** | [`excel-vba-core-and-error-handling`](skills/excel-vba-core-and-error-handling/SKILL.md) | `39` | `422` | **FLAGSHIP.** `Option Explicit`, speed guards, `Variant` arrays, `Dictionary`, `ErrHandler` logging, events, Unicode `ChrW`/`ADODB.Stream` & PPT bridge. [Perf](skills/excel-vba-core-and-error-handling/references/vba-performance-arrays-and-dictionary.md) · [Events/RTL](skills/excel-vba-core-and-error-handling/references/error-handling-events-rtl-and-ppt-bridge.md) |
| **11** | [`excel-vba-userforms-and-crud-apps`](skills/excel-vba-userforms-and-crud-apps/SKILL.md) | `38` | `445` | **FLAGSHIP.** Login/Role `UserForm` (`xlSheetVeryHidden`), `MultiPage` shell, full CRUD + live `ListBox` search, flat UI micro-interactions, progress bar & receipts. [CRUD](skills/excel-vba-userforms-and-crud-apps/references/login-multipage-and-crud-architecture.md) · [Micro-UI](skills/excel-vba-userforms-and-crud-apps/references/flat-ui-micro-interactions-and-receipts.md) |
| **12** | [`excel-office-scripts-and-power-automate`](skills/excel-office-scripts-and-power-automate/SKILL.md) | `39` | `436` | Zero-macro TypeScript `Automate` tab scripts, JSON/table APIs, Excel-for-Web, Power Automate flows & VBA migration matrix. [TS](skills/excel-office-scripts-and-power-automate/references/office-scripts-typescript-and-tables.md) · [Flows](skills/excel-office-scripts-and-power-automate/references/power-automate-flows-and-vba-migration.md) |
| **13** | [`excel-alerts-notifications-and-reminders`](skills/excel-alerts-notifications-and-reminders/SKILL.md) | `42` | `536` | **NEW `v1.3`.** No-VBA Notification Bell `🔔 (N)` & `Alerts` priority queue, `30/15/7/EXPIRED` docs, `ShowAlertToast` + `OnTime` cleanup, draft-first **Outlook COM** digest & env-var `Teams`/`Slack`/`Telegram`/WhatsApp webhooks. [Bell](skills/excel-alerts-notifications-and-reminders/references/no-vba-bell-center-and-expiry-alerts.md) · [VBA/Webhooks](skills/excel-alerts-notifications-and-reminders/references/vba-toast-outlook-and-webhook-alerts.md) |

### Domain 3: Formulas, Cleaning, Power Query & Stats (`4 Skills`)
| # | Skill | Startup | Active | Expert Summary & Reference Links |
| :-: | :--- | ---: | ---: | :--- |
| **14** | [`excel-formulas-dynamic-arrays-and-lambda`](skills/excel-formulas-dynamic-arrays-and-lambda/SKILL.md) | `42` | `413` | `XLOOKUP`, `FILTER`/`UNIQUE`/`SORT`, `VSTACK`, `LET`/`LAMBDA`/`BYROW`, `GROUPBY`/`PIVOTBY`, `REGEX*`, financial & date formulas, `#SPILL!` fixes. [Arrays](skills/excel-formulas-dynamic-arrays-and-lambda/references/lookup-dynamic-arrays-and-groupby.md) · [Lambda](skills/excel-formulas-dynamic-arrays-and-lambda/references/lambda-text-regex-financial-and-dates.md) |
| **15** | [`excel-data-cleaning-and-tables`](skills/excel-data-cleaning-and-tables/SKILL.md) | `40` | `419` | `Ctrl+T` Tables, `TRIM`/`CLEAN`/`CHAR(160)`, Arabic Alef/Ya/Tatweel normalization, Flash Fill, Blanks fill-down, date/number rescue & audits. [Tables](skills/excel-data-cleaning-and-tables/references/tables-structured-refs-and-cleaning-pipeline.md) · [Arabic/Clean](skills/excel-data-cleaning-and-tables/references/text-arabic-normalization-and-error-auditing.md) |
| **16** | [`excel-power-query-etl-and-m-code`](skills/excel-power-query-etl-and-m-code/SKILL.md) | `40` | `402` | `From Folder`/CSV/XLSX/PDF/Web/SAP ETL, `~$` temp exclusion, `Unpivot`, Merge/Append, M functions, Query Folding & Data Model (`>1M` rows). [ETL](skills/excel-power-query-etl-and-m-code/references/sources-profiling-cleaning-and-reshaping.md) · [M/Folding](skills/excel-power-query-etl-and-m-code/references/merges-m-functions-folding-and-data-model.md) |
| **17** | [`excel-statistics-and-megastat-addin`](skills/excel-statistics-and-megastat-addin/SKILL.md) | `40` | `420` | `MegaStat.xlam` install/unblock/missing-menu fix, Analysis ToolPak, *t*-tests, Chi-Square, ANOVA, Regression, `p-value` interpretation & Solver. [Install](skills/excel-statistics-and-megastat-addin/references/megastat-install-bilingual-and-toolpak.md) · [Tests](skills/excel-statistics-and-megastat-addin/references/statistical-tests-interpretation-and-solver.md) |

### Domain 4: Dashboards, Charts & Micro-UX (`3 Skills`)
| # | Skill | Startup | Active | Expert Summary & Reference Links |
| :-: | :--- | ---: | ---: | :--- |
| **18** | [`excel-pivot-tables-data-model-and-dax`](skills/excel-pivot-tables-data-model-and-dax/SKILL.md) | `41` | `413` | PivotTables, Calculated Items, `GetPivotData` OFF, Star Schema Data Model, DAX (`CALCULATE`/`SUMX`), camouflaged Slicers & `Report Connections`. [Pivots](skills/excel-pivot-tables-data-model-and-dax/references/pivottables-calculated-items-and-slicers.md) · [DAX](skills/excel-pivot-tables-data-model-and-dax/references/data-model-star-schema-and-dax.md) |
| **19** | [`excel-charts-visuals-and-mckinsey-graphics`](skills/excel-charts-visuals-and-mckinsey-graphics/SKILL.md) | `41` | `427` | McKinsey Radial Bar, Waterfall, Bullet, Speedometer Gauge, Bar Gantt, Heatmaps, Sparklines, 100% progress bars & Okabe-Ito palettes. [McKinsey](skills/excel-charts-visuals-and-mckinsey-graphics/references/mckinsey-radial-donut-waterfall-and-bullet.md) · [KPIs](skills/excel-charts-visuals-and-mckinsey-graphics/references/gantt-heatmap-sparklines-progress-and-kpi-cards.md) |
| **20** | [`excel-interactive-dashboards-and-micro-ux`](skills/excel-interactive-dashboards-and-micro-ux/SKILL.md) | `42` | `441` | **FLAGSHIP.** `Data`/`KPIs`/`Dashboard` separation, tabbed switchers, active pills, `▲/▼` deltas, Camera Tool, Split-Screen & live-linked PPT charts. [Arch](skills/excel-interactive-dashboards-and-micro-ux/references/dashboard-architecture-navigation-and-split-screen.md) · [Micro-UX](skills/excel-interactive-dashboards-and-micro-ux/references/micro-ux-controls-camera-tool-and-ppt-link.md) |

### Domain 5: Business Apps, Accounting/GL, Data Entry Ops, ERP, Sheets, AI, Modeling & MCP (`8 Skills`)
| # | Skill | Startup | Active | Expert Summary & Reference Links |
| :-: | :--- | ---: | ---: | :--- |
| **21** | [`excel-corporate-accounting-and-gl`](skills/excel-corporate-accounting-and-gl/SKILL.md) | `37` | `426` | Added `v1.2`. Full COA (`1xxx–5xxx`), Double-Entry GL (`Dr=Cr`), Trial Balance, P&L, Balance Sheet (`A=L+E`), Indirect Cash Flow, Month-End Close, VAT/ZATCA/ETA, AR/AP Aging, Bank Recon, Fixed Assets & EOSB. [GL/TB/FS](skills/excel-corporate-accounting-and-gl/references/coa-journal-trial-balance-and-statements.md) · [Tax/AR/EOSB](skills/excel-corporate-accounting-and-gl/references/tax-vat-reconciliation-ar-ap-and-eosb.md) |
| **22** | [`excel-data-entry-operations-and-qa`](skills/excel-data-entry-operations-and-qa/SKILL.md) | `39` | `443` | Added `v1.2`. High-speed keyboard clerk workflows, Append-Only Staging Table (`Raw → Post`), `@` Text ID/IBAN/Barcode lock, Arabic duplicate queue, Exception Quarantine, immutable audit trail & operator SLA KPIs. [Staging](skills/excel-data-entry-operations-and-qa/references/high-speed-clerk-workflows-and-staging.md) · [QA/SLA](skills/excel-data-entry-operations-and-qa/references/anomaly-detection-audit-trail-and-sla.md) |
| **23** | [`excel-accounting-inventory-pos-and-hr-apps`](skills/excel-accounting-inventory-pos-and-hr-apps/SKILL.md) | `39` | `455` | Operational SMB suite: Stock FIFO/WAC, POS Billing & Receipt, Payroll/Attendance/HR Tracker, CMMS & cross-link to `#21` GL/TB/Tax. [GL/VAT](skills/excel-accounting-inventory-pos-and-hr-apps/references/accounting-statements-bank-vat.md) · [POS/HR](skills/excel-accounting-inventory-pos-and-hr-apps/references/inventory-pos-payroll-cmms-apps.md) |
| **24** | [`excel-erp-odoo-zoho-migration-and-bridge`](skills/excel-erp-odoo-zoho-migration-and-bridge/SKILL.md) | `40` | `426` | Excel ↔ Odoo, Zoho Books/Inventory, SAP, Onyx Pro, ERPNext, QuickBooks & Xero templates, UTF-8 Arabic CSV hygiene, Opening Balances & scaling rules. [Templates](skills/excel-erp-odoo-zoho-migration-and-bridge/references/erp-import-export-templates.md) · [Hygiene](skills/excel-erp-odoo-zoho-migration-and-bridge/references/utf8-hygiene-reconciliation-and-scaling.md) |
| **25** | [`excel-financial-modeling-and-valuation`](skills/excel-financial-modeling-and-valuation/SKILL.md) | `39` | `417` | DCF, WACC, Terminal Value, LBO debt sweep, 3-statement forecast (`BS=0`), circular-ref switch, 1D/2D sensitivity, SaaS ARR/Cohort, Comps, CFO 4-color convention & Sharia note. [DCF/LBO](skills/excel-financial-modeling-and-valuation/references/three-statement-dcf-and-lbo.md) · [SaaS/Comps](skills/excel-financial-modeling-and-valuation/references/saas-comps-sensitivity-and-color-rules.md) |
| **26** | [`excel-google-sheets-and-apps-script`](skills/excel-google-sheets-and-apps-script/SKILL.md) | `39` | `439` | `QUERY`, `IMPORTRANGE`, `ARRAYFORMULA`, `GOOGLEFINANCE`, AppSheet, Apps Script triggers/menus/Gmail/PDF/`n8n` webhooks & Excel parity traps. [Sheets](skills/excel-google-sheets-and-apps-script/references/sheets-formulas-and-appsheet.md) · [Apps Script](skills/excel-google-sheets-and-apps-script/references/apps-script-automation-and-n8n.md) |
| **27** | [`excel-ai-copilot-python-and-openpyxl`](skills/excel-ai-copilot-python-and-openpyxl/SKILL.md) | `40` | `450` | M365 Copilot & Agent Mode, `=PY()` Python in Excel, prompt-injection guards on untrusted sheets & headless `openpyxl`/`xlsxwriter`/`xlwings` RTL generation. [Copilot/PY](skills/excel-ai-copilot-python-and-openpyxl/references/copilot-agent-mode-and-py-in-excel.md) · [openpyxl](skills/excel-ai-copilot-python-and-openpyxl/references/openpyxl-xlsxwriter-xlwings-guide.md) |
| **28** | [`excel-audit-and-mcp-workbook-control`](skills/excel-audit-and-mcp-workbook-control/SKILL.md) | `39` | `440` | Multi-scope forensic audit (hardcodes, unit drift, off-by-one `SUM`, `xlSheetVeryHidden`), `defusedxml` + headless recalc & Excel MCP server matrix (`haris-musa`/`negokaz`/`xlwings`/`OfficeCLI`). [Audit](skills/excel-audit-and-mcp-workbook-control/references/forensic-workbook-audit-and-recalc.md) · [MCP](skills/excel-audit-and-mcp-workbook-control/references/excel-mcp-servers-and-officecli-guide.md) |

---

## Ecosystem Comparison (Verified Public Repos)

| Repo / Server | Focus | How `excel-agent-skills` Complements or Differs |
| :--- | :--- | :--- |
| **`excel-agent-skills` (This Repo, `v1.3`)** | **28** skills + **4** `.bas` VBA modules + **148** ideas + EN/AR PDFs + **2** live `.xlsx` | Full desktop Company Interface, Color/Typography, Alerts, Corporate Accounting/GL, Data Entry Ops, VBA/UserForms, Arabic RTL, ERP/Odoo/Zoho, MegaStat, Google Sheets, Financial Modeling, MCP & 10-Dim Discovery Gate (`36` tok `-Lean`) |
| **`anthropics/skills` (`skills/xlsx`)** | Single official `.xlsx` generation/edit baseline | Great minimal baseline; our library adds 27 specialist domains, VBA & interactive UI shells |
| **`anthropics/financial-services`** | Institutional IB/PE modeling & audit (`xlsx-author`, `audit-xls`) | Direct inspiration for `#22` & `#23`; paired here with full GL/TB, Data Entry Ops & Arabic/RTL ERP workflows |
| **`iOfficeAI/OfficeCLI`** | CLI-first `.xlsx` + financial model tooling | Pair with Skill `#28` for path-addressed token-lean workbook execution |
| **`haris-musa` / `negokaz` / `xlwings` MCP** | Live Excel MCP tool servers | Use Skill `#28` to pick, wire & safety-guard live MCP servers against prompt injection |

> Full objective breakdown: **[`docs/guides/ECOSYSTEM_COMPARISON.md`](docs/guides/ECOSYSTEM_COMPARISON.md)**.

---

## Quick Install (Includes Mandatory English Guide PDF)

### 1) Clone the Repository
```bash
git clone https://github.com/HusamJad2003/excel-agent-skills.git
cd excel-agent-skills
```

### 2) Windows PowerShell (`Antigravity` / `Claude Code` / `OpenAI Codex` / `Cursor`)
```powershell
# Preview without making changes (Dry-Run)
.\scripts\install-skills.ps1 -DryRun

# Full install: all 28 ultra-lean skills (1,114 startup est. tokens) + mandatory EN Guide PDF
.\scripts\install-skills.ps1 -Force

# -Lean install: ONLY orchestrator at top level (36 startup tokens; 27 specialists nested!)
.\scripts\install-skills.ps1 -Lean -Force

# Other AI IDEs / CLIs
.\scripts\install-skills.ps1 -TargetDir "$HOME\.claude\skills" -Force
.\scripts\install-skills.ps1 -TargetDir "$HOME\.codex\skills" -Lean -Force
.\scripts\install-skills.ps1 -TargetDir "$HOME\.cursor\skills" -Force
```

### 3) macOS / Linux Bash
```bash
chmod +x ./scripts/install-skills.sh
./scripts/install-skills.sh --dry-run
./scripts/install-skills.sh --force               # Full 28 skills (1,114 startup tokens)
./scripts/install-skills.sh --lean --force        # Orchestrator only (36 startup tokens)
./scripts/install-skills.sh --target "${HOME}/.claude/skills" --force
./scripts/install-skills.sh --target "${HOME}/.codex/skills" --lean --force
./scripts/install-skills.sh --target "${HOME}/.cursor/skills" --force
```

| AI Agent / Tool | Recommended Install Directory |
| :--- | :--- |
| **Google Antigravity** | `~/.gemini/config/skills` |
| **Claude Code** | `~/.claude/skills` |
| **OpenAI Codex** | `~/.codex/skills` |
| **Cursor** | `~/.cursor/skills` |
| **GitHub Copilot** | Project `.github/skills` (via `-TargetDir` / `--target`) |

---

## Connected Office Skills Ecosystem (12 Standalone Repos)

| # | Standalone Repo | Microsoft + Google Pair | Skills | Status | Role in Combined Office Stack |
| :-: | :--- | :--- | :-: | :--- | :--- |
| 1 | **`excel-agent-skills`** *(this repo)* | **Excel + Google Sheets (`Code.gs`)** | **`28`** | Verified (`v1.6.0`) | Company UI, Accounting/GL, Data Entry Ops, Color/Typography, Alerts, VBA, Power Query, DAX & Google Sheets (`Code.gs`) |
| 2 | **[`powerpoint-agent-skills`](https://github.com/HusamJad2003/powerpoint-agent-skills)** | **PowerPoint + Google Slides** | **`27`** | Verified | Boardroom decks, Morph/3D, SCQA consulting, VBA micro-interactions & Excel-linked charts |
| 3 | **[`access-agent-skills`](https://github.com/HusamJad2003/access-agent-skills)** | **Access + SharePoint** | **`12`** | Verified (`v1.0.0`) | `.accdb`/`.accde`, 3NF, ACE SQL, FE/BE split, DAO/ADO VBA, RTL reports, SharePoint Lists (`5K LVT / 30M`), SQL Server upsize & Excel/PPT bridges |
| 4 | **[`word-docs-agent-skills`](https://github.com/HusamJad2003/word-docs-agent-skills)** | **Word + Google Docs** | **`3`** | `v1.0.0` Experimental | Long-form documents, styles, mail merge, RTL reports & Google Docs workflows |
| 5 | **[`outlook-gmail-agent-skills`](https://github.com/HusamJad2003/outlook-gmail-agent-skills)** | **Outlook + Gmail / Calendar** | **`3`** | `v1.0.0` Experimental | Email triage, drafts, scheduling, calendar automation & dual-platform inbox workflows |
| 6 | **[`teams-meet-chat-agent-skills`](https://github.com/HusamJad2003/teams-meet-chat-agent-skills)** | **Teams + Google Meet / Chat** | **`3`** | `v1.0.0` Experimental | Channels, meetings, transcripts, chat bots & collaboration governance |
| 7 | **[`onenote-keep-agent-skills`](https://github.com/HusamJad2003/onenote-keep-agent-skills)** | **OneNote + Keep / NotebookLM** | **`3`** | `v1.0.0` Experimental | Knowledge bases, quick capture, meeting notes & NotebookLM synthesis |
| 8 | **[`powerbi-looker-agent-skills`](https://github.com/HusamJad2003/powerbi-looker-agent-skills)** | **Power BI + Looker Studio** | **`3`** | `v1.0.0` Experimental | Star schemas, DAX/Power Query BI dashboards & Looker Studio reporting |
| 9 | **[`project-planner-agent-skills`](https://github.com/HusamJad2003/project-planner-agent-skills)** | **MS Project / Planner + Sheets Gantt** | **`3`** | `v1.0.0` Experimental | Schedules, WBS, Planner boards, Project Online EOL migration & Sheets Gantt |
| 10 | **[`visio-diagrams-agent-skills`](https://github.com/HusamJad2003/visio-diagrams-agent-skills)** | **Visio + draw.io / Drawings / Mermaid** | **`3`** | `v1.0.0` Experimental | Flowcharts, BPMN, org/network diagrams & code-driven Mermaid/draw.io visuals |
| 11 | **[`publisher-design-agent-skills`](https://github.com/HusamJad2003/publisher-design-agent-skills)** | **Publisher EOL → Word/PPT + Slides/Canva** | **`3`** | `v1.0.0` Experimental | Print/layout migration off Publisher EOL into Word/PPT, Google Slides & Canva |
| 12 | **[`megastat-stats-agent-skills`](https://github.com/HusamJad2003/megastat-stats-agent-skills)** | **MegaStat + ToolPak + Sheets/Python Stats** | **`3`** | `v1.0.0` Experimental | Statistical testing, regression, ANOVA, ToolPak & Sheets/Python parity |

See [`docs/guides/OFFICE_ECOSYSTEM_INDEX.md`](docs/guides/OFFICE_ECOSYSTEM_INDEX.md) for the full 12-repo index and cross-app links.

---

## Author & Contact

**Husam Jad**
- **Email:** [husam.jad@outlook.com](mailto:husam.jad@outlook.com)
- **LinkedIn:** [linkedin.com/in/husam-j-566778413](https://www.linkedin.com/in/husam-j-566778413)
- **GitHub:** [github.com/HusamJad2003](https://github.com/HusamJad2003)
- **Portfolio:** [husam-jad-portfolio.vercel.app](https://husam-jad-portfolio.vercel.app)

---

## License

Released under the **[MIT License](LICENSE)** — © 2026 Husam Jad.
