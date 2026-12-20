# Master Excel Intake Interview & 22-Skill Routing Matrix

Reference guide for **`excel-studio-orchestrator`**. Conduct this structured intake **in the user's own language** before invoking specialist Excel skills. Never let downstream specialists repeat questions already locked here.

---

## 1. Round 1 — Compact Studio Intake (6 Questions)

Send all 6 questions together in **one clean, scannable message**. Keep each question concise, offer concrete options, and mark one **`(Recommended)`** default so users can reply in seconds (e.g., *"1B, 2 default, 3A, 4 #185C37, 5 .xlsm VBA, 6 XLSX + PDF"*).

```markdown
Before I start building, let's lock the architecture and design direction (reply with short choices, or say **"use recommended defaults"** to fast-track):

1. **Goal & Workbook Archetype:** What Excel or Sheets solution are we building, who uses it, and what is the primary workflow?
   - Options: Company Interface / App Shell · Macro/VBA UserForm CRUD App · Interactive KPI Dashboard · Financial Model (DCF/LBO/3-Statement) · Data Entry / Inventory / POS / Accounting · Forensic Audit / MCP Control · Power Query ETL / Stats · ERP/Odoo/Zoho Migration · Google Sheets / AI / Python Workbook
   - *(Recommended: state best fit from the user's request)*

2. **Language, Script, Locale & Paper Size:** Which output language, sheet direction (`LTR` / `RTL` / `BiDi`), formula list separator (`,` vs `;`), currency/date format, fiscal year start, and print paper (`A4` vs `Letter`)?
   - *(Recommended: match prompt language, English canonical formulas with locale note, Western digits `0-9`, `A4` for MENA/EU/global or `Letter` for US/CA, Jan FY start)*

3. **Visual Aesthetic & Shell Mode:** Choose one signature visual direction:
   - **A.** Executive Slate + Forest Excel Green (crisp `#F8FAFC` canvas, `#0F172A` dark sidebar, `#185C37` accent)
   - **B.** Corporate Navy Consulting (light neutral `#FFFFFF`, `#1E293B` primary, `#0284C7` accent — Gray + 1 Accent)
   - **C.** Warm Financial Print (ivory `#FAF9F6`, charcoal `#27272A`, burgundy/amber `#9A5B32` accent)
   - **D.** Light Minimal SaaS (pure white `#FFFFFF`, soft rail `#F1F5F9`, indigo/teal `#0F766E` accent)
   - **E.** Intentional Dark Command Center (obsidian `#0F172A`, slate cards `#1E293B`, emerald/gold accents — zero neon box soup)
   - *(Recommended: A for Company Interface Apps, B for boardroom dashboards/reports, D for daily data-entry forms)*

4. **Brand Colors & Typography:** Do you have corporate HEX colors, a company logo, or preferred script-safe fonts?
   - *(Recommended: WCAG AA `>= 4.5:1` palette + `Segoe UI` / `Aptos` / `Arial` for Latin & Arabic, `Noto Sans SC/TC/JP/KR` for CJK)*

5. **Automation & Security Mode:** Which runtime environment must this workbook work in?
   - **No-Macro `.xlsx`** (`Ctrl+K` hyperlinks, Excel 365 formulas, Office Scripts / Web-safe)
   - **Desktop Macro `.xlsm`** (Macro Recorder, Ribbon/Kiosk UI, VBA `UserForms`, `xlSheetVeryHidden` roles)
   - **Cloud Hybrid** (Excel for Web + `Office Scripts` + `Power Automate`, or **Google Sheets + Apps Script**)
   - **Code Pipeline** (`openpyxl` / `xlsxwriter` / `xlwings` / `=PY()`)
   - *(Recommended: `.xlsx` when sharing externally or on Web/Mac/Mobile; `.xlsm` for desktop Company App Shells & CRUD)*

6. **Data Sources, Scale & Deliverables:** Row count (`<10k`, `10k–500k`, `>1M` → Data Model), existing files/ERP schemas, and output format(s)?
   - Formats: `.xlsx` · `.xlsm` · `.xltx` · `.pdf` · `.csv` (UTF-8) · `.bas` VBA modules · `.osts` Office Script · `.gs` Apps Script
```

---

## 2. Round 2 — Conditional Deep-Dive Banks (Max 3 Questions)

Trigger **only** the single block matching unresolved details from Round 1:

### A. Company Interface App Shell & Security Spec
1. **Shell Immersion:** Standard Excel chrome, **App Mode** (hide Gridlines + Headings + Formula Bar + Sheet Tabs, keep Ribbon collapsed), or full **Kiosk Mode** (hide Ribbon + safe `Restore Excel UI` exit button)?
2. **Access Control:** Single shared workspace, or **Role-Based Login** (`Admin` / `Manager` / `Data Entry` / `Viewer` using `xlSheetVeryHidden` + salted hash check — note: Excel VBA is UX gating, not cryptographic DRM)?
3. **Navigation Edge:** Left dark sidebar (LTR), Right dark sidebar (RTL), Top horizontal tab bar, or floating Launchpad + sidebar?

### B. Macros, VBA, UserForms & Automation Spec
1. **Automation Tier:** No-code Macro Recorder (`PERSONAL.XLSB` or button), production `.bas` modules (`Option Explicit` + `Variant` array bulk I/O), full `MultiPage` UserForm CRUD app, or cloud `Office Scripts` + `Power Automate`?
2. **Micro-Interactions:** Status toast bar, hover/click color shift, progress bar, animated KPI refresh, or confirmation undo/backup before destructive Delete?
3. **Target Office Versions:** Windows Excel 365/2021 only, or cross-platform Mac Excel (no ActiveX, no `Scripting.Dictionary`, no `ADODB.Stream`!)?

### C. Business App, Accounting, ERP & Data Scale Spec
1. **Operational Modules:** Chart of Accounts + Double-Entry Journal, POS + Barcode Receipt, Inventory/Batch/Expiry, HR/Payroll/Attendance, or CMMS Maintenance?
2. **ERP Bridge Target:** Manual templates or migration to **Odoo**, **Zoho Books/Inventory**, **SAP**, **Onyx Pro**, **ERPNext**, **QuickBooks**, or **Xero**?
3. **Data Scale & Refresh:** Static snapshot, Power Query `From Folder` / `CSV` / `PDF` / `Web` refresh, or `>1,048,576` rows routed to **Data Model + Power Pivot DAX**?

### D. Multilingual, BiDi & Printing Spec
1. **Single vs. Bilingual Workbook:** Monolingual, dual-language sheet toggle (`EN` / `AR`), or separate mirrored LTR/RTL files?
2. **Excel UI Language:** Is the user's desktop Excel UI non-English (show localized Ribbon & formula names alongside canonical English)?
3. **Print & PDF Distribution:** Single-page executive brief (`Fit Sheet on One Page`), multi-page ledger (`Fit All Columns on One Page` + `Print Titles`), batch invoice PDF export, or ink-saving Black & White?

---

## 3. Curated Corporate Aesthetic Presets (Anti-AI-Slop)

| Preset | Canvas | Card Surface | Sidebar / Primary | Focal Accent | Text | Best For |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **Executive Excel Green** | `#F8FAFC` | `#FFFFFF` | `#0F172A` | `#185C37` | `#0F172A` | Company Interface App Shells, POS, Inventory, Finance |
| **Corporate Navy Consulting** | `#FFFFFF` | `#F4F6F9` | `#1E293B` | `#0284C7` | `#0F172A` | Boardroom KPI dashboards, consulting models, audit packs |
| **Warm Financial Print** | `#FAF9F6` | `#FFFFFF` | `#27272A` | `#9A5B32` | `#18181B` | Executive PDF packs, investor statements, annual reports |
| **Light Minimal SaaS** | `#FFFFFF` | `#F8FAFC` | `#F1F5F9` | `#0F766E` | `#0F172A` | High-speed Data Entry forms, HR/CRM trackers, Google Sheets |
| **Refined Command Obsidian** | `#0F172A` | `#1E293B` | `#020617` | `#10B981` | `#F8FAFC` | Operations wallboards (explicit request only; zero neon borders) |

**Contrast Rule:** Every text/background pair must meet WCAG AA **`>= 4.5:1`** (large KPI numbers `>= 3.0:1`). Reserve red `#DC2626` strictly for negative deltas, `REORDER` alerts, errors, and unbalanced checks (`Debit <> Credit`).

---

## 4. Complete 23-Skill Routing Matrix (1 Orchestrator + 22 Specialists)

| Domain | Skill Folder Name | Trigger Keywords / Scenarios | Key Input / Output |
| :--- | :--- | :--- | :--- |
| **Hub** | `excel-studio-orchestrator` | Multi-domain builds, new company systems, Swarm coordination | User goal → Locked Brief + Skill Route |
| **D1** | `excel-company-interface-app-shell` | Company UI, app shell, splash/login, dark sidebar, kiosk hide ribbon | Brand kit + modules → App-like `.xlsx`/`.xlsm` shell |
| **D1** | `excel-ribbon-buttons-and-shortcuts` | Shortcuts, QAT, Ribbon paths, `customUI14.xml`, key-tips | Task list → Click paths, XML, Win/Mac atlas |
| **D1** | `excel-spreadsheet-design-and-themes` | Colors, fonts, spacing, `Data`/`Calc`/`UI`/`Archive`, `Ctrl+T` styling | Raw sheet → Branded, `###`-free layered workbook |
| **D1** | `excel-printing-pdf-and-page-setup` | Cut-off prints, `Fit All Columns`, `Print Titles`, A4/Letter, PDF batch | Workbook → Crisp print setup + PDF export |
| **D1** | `excel-forms-data-entry-and-validation` | Data entry forms, dropdowns, cascading lists, barcode, duplicate blockers | Field spec → Protected input-only form + validation |
| **D2** | `excel-macro-recorder-and-no-code-automation` | Record macro, `PERSONAL.XLSB`, Paste Values button, Unblock MOTW | Manual steps → No-code macro + `.xlsm` guard |
| **D2** | `excel-vba-core-and-error-handling` | Production VBA, `Option Explicit`, arrays, `Dictionary`, error logs, events | Spec → Fast `.bas` modules + audit log |
| **D2** | `excel-vba-userforms-and-crud-apps` | UserForm login, `MultiPage`, CRUD, live search, flat UI micro-interactions | Entity schema → Desktop CRUD UserForm app |
| **D2** | `excel-office-scripts-and-power-automate` | Cloud automation, `Automate` tab TS, SharePoint/email flows, Web Excel | Workflow → `ExcelScript` + Power Automate flow |
| **D3** | `excel-formulas-dynamic-arrays-and-lambda` | `XLOOKUP`, `FILTER`/`UNIQUE`, `LET`/`LAMBDA`, `GROUPBY`/`PIVOTBY`, `#SPILL!` | Calc rules → Audited formulas (locale-safe) |
| **D3** | `excel-data-cleaning-and-tables` | Dirty CSVs, `CHAR(160)`, Arabic normalization, `Text to Columns`, `Ctrl+T` | Messy range → Clean normalized Excel Table |
| **D3** | `excel-power-query-etl-and-m-code` | `From Folder`, `Unpivot`, `Merge`/`Append`, M code, Data Model `>1M` rows | Multi-file inputs → One-click `Refresh All` ETL |
| **D3** | `excel-statistics-and-megastat-addin` | `MegaStat.xlam`, `ToolPak`, *t*-test, ANOVA, regression, `Solver`, `STAT 110` | Dataset → Verified stats + plain-language `p-value` |
| **D4** | `excel-pivot-tables-data-model-and-dax` | PivotTables, Star Schema, Power Pivot DAX, camouflaged Slicers/Timelines | Tables → Connected Pivot/DAX model |
| **D4** | `excel-charts-visuals-and-mckinsey-graphics` | Radial bar, Waterfall, Bullet, Gantt, Heatmap, Sparklines, KPI Hero | Aggregated series → Okabe-Ito consulting charts |
| **D4** | `excel-interactive-dashboards-and-micro-ux` | Tab switchers, active pills, Camera Tool, delta arrows, Excel→PPT links | KPIs + charts → Interactive executive dashboard |
| **D5** | `excel-accounting-inventory-pos-and-hr-apps` | COA, Double-Entry, Trial Balance, VAT, Stock/FIFO, POS, Payroll, CMMS | Business rules → Operational template + checks |
| **D5** | `excel-erp-odoo-zoho-migration-and-bridge` | Odoo, Zoho Books/Inventory, SAP, Onyx, ERPNext, QuickBooks CSV import | Legacy Excel → Validated UTF-8 ERP import pack |
| **D5** | `excel-google-sheets-and-apps-script` | `QUERY`, `IMPORTRANGE`, `ARRAYFORMULA`, Apps Script, AppSheet, n8n | Sheet spec → Cloud sheet + `.gs` triggers |
| **D5** | `excel-ai-copilot-python-and-openpyxl` | Copilot/Agent Mode, `=PY()`, `openpyxl`/`xlsxwriter`/`xlwings`, prompt safety | Data/code spec → Automated workbook or AI prompt |
| **D5** | `excel-financial-modeling-and-valuation` | DCF, WACC, LBO, 3-statement model, debt sweep, sensitivity, SaaS ARR, Comps | Assumptions → Balanced integrated model + valuation |
| **D5** | `excel-audit-and-mcp-workbook-control` | Forensic audit, buried hardcodes, `defusedxml`/recalc, Excel MCP & `OfficeCLI` | Existing `.xlsx`/`.xlsm` → Audit report or MCP wiring |

---

## 5. Common Multi-Skill Playbooks (Exact Sequence)

| Goal | Recommended Skill Chain |
| :--- | :--- |
| **Full Company Interface App (No-VBA)** | `company-interface-app-shell` → `spreadsheet-design-and-themes` → `forms-data-entry-and-validation` → `formulas-dynamic-arrays-and-lambda` → `interactive-dashboards-and-micro-ux` → `printing-pdf-and-page-setup` |
| **Full Company Desktop App (VBA + UserForms)** | `company-interface-app-shell` → `vba-core-and-error-handling` → `vba-userforms-and-crud-apps` → `accounting-inventory-pos-and-hr-apps` → `printing-pdf-and-page-setup` |
| **Automated Monthly BI Report** | `power-query-etl-and-m-code` → `data-cleaning-and-tables` → `pivot-tables-data-model-and-dax` → `charts-visuals-and-mckinsey-graphics` → `interactive-dashboards-and-micro-ux` |
| **ERP / Odoo / Zoho Data Migration** | `data-cleaning-and-tables` → `erp-odoo-zoho-migration-and-bridge` → `formulas-dynamic-arrays-and-lambda` (reconciliation checks) |
| **Batch Python Workbook Factory** | `spreadsheet-design-and-themes` → `ai-copilot-python-and-openpyxl` → `printing-pdf-and-page-setup` (+ Excel COM PDF visual check) |
| **Institutional Financial Model** | `spreadsheet-design-and-themes` → `financial-modeling-and-valuation` → `audit-and-mcp-workbook-control` → `printing-pdf-and-page-setup` |
| **Forensic Workbook Audit / MCP Control** | `audit-and-mcp-workbook-control` → `data-cleaning-and-tables` / `formulas-dynamic-arrays-and-lambda` (remediation) |
| **Executive Deck Live Feed** | `interactive-dashboards-and-micro-ux` → `ppt-excel-linked-charts-and-batch-decks` (PowerPoint repo) / `ppt-vba-macros-and-micro-interactions` |

---

## 6. Locked Pre-Build Confirmation Brief Template

Fill every line before calling specialist skills (or emit once immediately when Fast-Track is requested):

```markdown
### Confirmed Excel Technical & Design Brief
- **Deliverable & Audience:** [app/report type, user role, primary workflow]
- **Language / Script / Locale:** [language · LTR/RTL/CJK/BiDi · `,` or `;` · numerals · currency/date · A4/Letter · FY start]
- **Shell & Runtime Mode:** [`.xlsx` No-VBA / `.xlsm` VBA / Web Office Scripts / Google Sheets / Python `openpyxl`]
- **Aesthetic Preset & Tokens:** [Preset name] · Canvas `#______` · Card `#______` · Sidebar `#______` · Accent `#______` · Text `#______`
- **Typography:** Display `[font]` · Body `[font]` · Numeric `Tabular` (`Segoe UI` / `Aptos` / `Arial` / `Noto Sans`)
- **Layer Architecture:** `UI` tabs · `Calc` / `Model` · `Data` (Tables) · `Archive` / `Logs` · `System` (`xlSheetVeryHidden`)
- **Security & Printing:** [Role gating / Sheet Protection / Trusted Location / Fit mode / Batch PDF]
- **Outputs & Verification:** [file paths + formula audit + Excel COM PDF/PNG check + macro restore test]
- **Routed Skill Sequence:**
  1. `[excel-skill-1]` — [scope]
  2. `[excel-skill-2]` — [scope]
```

### Downstream Handoff Instruction
> *"The Master Excel Brief above is locked. Skip duplicate discovery questions already answered here; ask only if a strictly missing technical parameter blocks execution, and enforce your Hard Engineering & Multilingual Guards."*

---

## 7. Real Reference Sources (`excel_and_gsheets_master_catalog.csv`)
- Leila Gharani — *Make Excel Feel Like an App (4 Secret Navigation Tricks)* (`557,213` views): https://www.youtube.com/watch?v=pIh0dzyz2bw
- Kenji Explains — *Make a Custom Sidebar in Excel* (`698,091` views): https://www.youtube.com/watch?v=fJ7-7irXah8
- Excel For Freelancers — *Learn How To Create This Mini ERP Application With Invoicing, Purchasing & Dashboard* (`1,193,507` views): https://www.youtube.com/watch?v=4_mbTZgfoz0
- Excel For Freelancers — *Excel User Login & Security Rights: Each User Sees Only Their Sheets* (`368,195` views): https://www.youtube.com/watch?v=0ahYoy5L3ec
