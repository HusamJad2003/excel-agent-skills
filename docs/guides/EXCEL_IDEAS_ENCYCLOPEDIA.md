# Excel, Google Sheets, Accounting & ERP Ideas Encyclopedia (148 Curated Entries)

Deduplicated, actionable catalog of **`148` distinct practical applications, automations, visuals, formulas, macros, accounting & valuation models, ERP bridges, forensic audit/MCP patterns, and AI workflows** distilled from our **`17,160`-video YouTube corpus** (`4,663.4 h`), **`120` local `.mp4` training videos**, public ecosystem gap analysis (`anthropics/financial-services`, `OfficeCLI`, Excel MCP servers), and existing Excel/MegaStat skill playbooks — mapped cleanly to all **23 skills** in `excel-agent-skills`.

> **Provenance:** Companion statistics and exact verified YouTube URLs live in [`../research/excel-video-library-distillation.md`](../research/excel-video-library-distillation.md). No inflated or fabricated counts are claimed.

---

## 1. Distribution Across the Orchestrator & 5 Domains

| Domain | Entries | Mapped Skills |
| :--- | ---: | :--- |
| **Orchestrator — Multi-Skill Blueprints** | **`6`** | `excel-studio-orchestrator` (`6`) |
| **Domain 1 — Company UI & Core Craft** | **`32`** | `excel-company-interface-app-shell` (`8`), `excel-ribbon-buttons-and-shortcuts` (`6`), `excel-spreadsheet-design-and-themes` (`6`), `excel-printing-pdf-and-page-setup` (`6`), `excel-forms-data-entry-and-validation` (`6`) |
| **Domain 2 — Macros, VBA & Automation** | **`26`** | `excel-macro-recorder-and-no-code-automation` (`6`), `excel-vba-core-and-error-handling` (`6`), `excel-vba-userforms-and-crud-apps` (`8`), `excel-office-scripts-and-power-automate` (`6`) |
| **Domain 3 — Formulas, Cleaning, Power Query & Stats** | **`24`** | `excel-formulas-dynamic-arrays-and-lambda` (`6`), `excel-data-cleaning-and-tables` (`6`), `excel-power-query-etl-and-m-code` (`6`), `excel-statistics-and-megastat-addin` (`6`) |
| **Domain 4 — Dashboards, Charts & Micro-UX** | **`18`** | `excel-pivot-tables-data-model-and-dax` (`6`), `excel-charts-visuals-and-mckinsey-graphics` (`6`), `excel-interactive-dashboards-and-micro-ux` (`6`) |
| **Domain 5 — Business Apps, Valuation, Sheets, Audit/MCP & AI/Py** | **`42`** | `excel-accounting-inventory-pos-and-hr-apps` (`8`), `excel-erp-odoo-zoho-migration-and-bridge` (`6`), `excel-google-sheets-and-apps-script` (`6`), `excel-ai-copilot-python-and-openpyxl` (`6`), `excel-financial-modeling-and-valuation` (`8`), `excel-audit-and-mcp-workbook-control` (`8`) |
| **TOTAL** | **`148`** | **All `23` skills covered (`6–8` curated entries each)** |

---

## 2. Orchestrator — End-to-End Multi-Skill Blueprints (`6` Entries)

| ID | Application / Blueprint | Primary Outcome | Level | Mapped Skill |
| :--- | :--- | :--- | :---: | :--- |
| `EX-001` | **Company Operating System Starter Pack** | 7-tab executive `.xlsx`/`.xlsm` combining Home, Dashboard, DataEntry, Inventory, Accounting, ArabicRTL & Transactions | Int | [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) |
| `EX-002` | **SME Month-End Close Pipeline** | Power Query bank/ERP ingest → Double-entry reconciliation → Financial Statements → 1-click PDF pack | Adv | [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) |
| `EX-003` | **Bilingual Corporate Template Kit (EN+AR)** | Dual LTR/RTL workbook with synchronized `Strings` sheet, mirrored sidebar, A4/Letter print presets | Int | [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) |
| `EX-004` | **Automated Board Reporting Bridge** | Excel KPI hub linked live to PowerPoint slides (`Paste Link` + Skill #27 VBA refresh macro) | Adv | [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) |
| `EX-005` | **Excel-to-Odoo/Zoho Cutover Playbook** | Clean master data → UTF-8 CSV exports → opening balances → post-import trial balance check | Adv | [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) |
| `EX-006` | **Hybrid Cloud+Desktop Automation Stack** | Power Query ETL + Office Scripts/Power Automate nightly digest + Desktop VBA CRUD only where required | Adv | [`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md) |

---

## 3. Domain 1 — Company UI & Core Craft (`32` Entries)

### `excel-company-interface-app-shell` (`8` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-007` | **No-VBA Hyperlink App Shell** | Dark sidebar shape buttons wired via `Ctrl+K` (*Place in This Document*) — works on Web/Mac/iPad | Beg |
| `EX-008` | **VBA Kiosk Shell + Safe Escape Hatch** | `SHOW.TOOLBAR("Ribbon",FALSE)` + hidden Formula Bar/Tabs + `Activate/Deactivate` restore + `Ctrl+Shift+R` | Adv |
| `EX-009` | **Workbook-Scoped `customUI14.xml` RibbonX** | `startFromScratch="true"` custom corporate tab that never leaks into other open workbooks | Adv |
| `EX-010` | **Role-Based Splash / Login Gate** | `xlSheetVeryHidden` operational tabs + salted-hash login UserForm revealing tabs per role | Adv |
| `EX-011` | **Mirrored Arabic RTL Company Shell** | `DisplayRightToLeft = True` rendering `A:C` sidebar on the **right** with right-aligned KPI cards | Int |
| `EX-012` | **Curved Active-Tab Cutout Sidebar** | Overlapping rounded-pill active indicator blending seamlessly into the workspace canvas (zero VBA) | Int |
| `EX-013` | **Horizontal Top-Tab Compact Menu** | Space-saving horizontal navigation strip inspired by `qxVl2vjWRUw` for wide financial grids | Int |
| `EX-014` | **Dark / Light Theme Switcher Control** | Centralized palette table + single macro repainting shapes, headers & cards between Daylight/Dark | Adv |

### `excel-ribbon-buttons-and-shortcuts` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-015` | **Custom Quick Access Toolbar (QAT) Cockpit** | Pin Paste Values, Freeze Panes, Clear Filters & Print Preview to `Alt+1..9` muscle memory | Beg |
| `EX-016` | **Keyboard-Only Navigation Sprint Pack** | `Ctrl+Arrow`, `Ctrl+Shift+L`, `Alt+=`, `Ctrl+T`, `Ctrl+~`, `F4` repeat & `Alt+H+O+I` autofit | Beg |
| `EX-017` | **Key-Tip Friendly Custom Ribbon Tab** | Custom XML `keytip` accelerators for repetitive accounting review actions | Adv |
| `EX-018` | **One-Key Format Painter & Multi-Apply** | Double-click Format Painter + `F4` repeat across non-adjacent executive summary rows | Beg |
| `EX-019` | **Locale-Safe Formula Entry Playbook** | Quick switch card for `,`/`;` list separators, `Ctrl+.` corners & `Ctrl+;` / `Ctrl+Shift+:` stamps | Beg |
| `EX-020` | **Ribbon Minimalist Collapse Workflow** | `Ctrl+F1` toggle + Focus Mode (`View > Focus Cell`) for live screen-share demos | Beg |

### `excel-spreadsheet-design-and-themes` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-021` | **4-Layer Workbook Architecture** | Strict `UI` / `Input` / `Calc` / `Data & Archive` tab colors & ordering | Beg |
| `EX-022` | **3-Tier Design Token Palette Sheet** | Primitive → Semantic → Component hex tokens (`#185C37`, `#0F172A`, `#F8FAFC`) WCAG AA checked | Int |
| `EX-023` | **Colorblind-Safe Okabe-Ito Status Kit** | Dual-encoded icons (`▲`/`▼`/`!`) + hues safe for deuteranopia/protanopia readers | Int |
| `EX-024` | **`###`-Free Auto-Sized Column Standard** | Explicit safe min-widths for currencies, timestamps, IDs & wrapped headers (never shrink blindly) | Beg |
| `EX-025` | **Script-Safe Multilingual Typography Kit** | `Segoe UI`/`Aptos` + `IBM Plex Sans Arabic`/`Cairo` + `Noto Sans CJK` rules preventing glyph clipping | Int |
| `EX-026` | **Clean Sheet Hygiene Audit** | Trim unused ghost columns (`Ctrl+End` reset), remove merged cells in data tables, unify number formats | Beg |

### `excel-printing-pdf-and-page-setup` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-027` | **One-Page Executive Dashboard PDF** | `Landscape` + `Fit Sheet on One Page` + Narrow margins + Horizontal centering | Beg |
| `EX-028` | **Multi-Page Ledger with Repeating Headers** | `Fit All Columns on One Page` + `Print Titles ($1:$2)` + page `X of Y` footer | Beg |
| `EX-029` | **Exact `Print Area` Excluding Helper Cells** | Lock printable invoice/dashboard rectangle so off-sheet staging notes never print | Beg |
| `EX-030` | **Batch Sheet-Group Print (With Ungroup Guard)** | `Ctrl+Click` target tabs → `Print Active Sheets` → **mandatory Ungroup** to stop overwriting cells | Int |
| `EX-031` | **`A4` vs. `Letter` Dual-Region Pack** | Explicit regional preset selector preventing vertical overflow across EU/MENA vs. US offices | Int |
| `EX-032` | **Ink-Saving Black & White Financial Print** | `Page Setup > Sheet > Black and white` + draft toggle for internal audit binders | Beg |

### `excel-forms-data-entry-and-validation` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-033` | **Built-In Quick Data Entry Form** | Pin `Form...` command to QAT for instant zero-code CRUD cards over any `Ctrl+T` table | Beg |
| `EX-034` | **Cascading Dependent Dropdowns** | Category → Subcategory validation using `FILTER`/`UNIQUE` spill ranges (or `INDIRECT` legacy) | Int |
| `EX-035` | **Zero-Duplicate ID Blocker** | Custom Data Validation `=COUNTIF($A$2:$A$5000, A2)=1` stopping duplicate invoice/SKU keys | Int |
| `EX-036` | **Barcode Scanner Rapid Receiving Form** | Text-formatted SKU cell (`@` preventing scientific notation!) + auto-enter tab order + timestamp | Int |
| `EX-037` | **Protected Operator Input-Only Sheet** | Unlock `#EFF6FF` input cells only, disable formula cell selection, add Input Messages & Stop Alerts | Int |
| `EX-038` | **Searchable Dropdown Autocomplete** | Helper `FILTER(List, ISNUMBER(SEARCH(cell, List)))` or Excel 365 native type-ahead dropdowns | Int |

---

## 4. Domain 2 — Macros, VBA & Automation (`26` Entries)

### `excel-macro-recorder-and-no-code-automation` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-039` | **No-Code Data Entry & Transfer Form** | Record `Copy → Paste Values` transfer + clear form + button assignment (`1U5NdPD9Kac` pattern) | Beg |
| `EX-040` | **`PERSONAL.XLSB` Daily Formatter Macro** | Global startup workbook applying brand header, AutoFit, filters & print setup to any CSV dump | Int |
| `EX-041` | **Relative vs. Absolute Recording Drill** | Toggle `Use Relative References` properly for repeatable row-by-row cleaning macros | Beg |
| `EX-042` | **`.xlsm` vs. `.xlsx` Pre-Save Guard** | Prevent accidental macro stripping when saving automated templates | Beg |
| `EX-043` | **Trusted Locations & Mark-of-the-Web Unblock** | Windows File Properties `Unblock` + dedicated Trusted Folder (never "Enable All Macros") | Int |
| `EX-044` | **Shape/Icon Macro Launcher Bar** | Clean rounded icon buttons assigned to recorded routines with clear hover labels | Beg |

### `excel-vba-core-and-error-handling` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-045` | **`modErrorAndSpeed.bas` Harness** | Snapshot/restore `ScreenUpdating`, `Calculation`, `EnableEvents` + `AuditLog` error writer | Int |
| `EX-046` | **100× Faster `Variant` Array Bulk I/O** | Read table into RAM array → transform → write back in one shot (zero cell loops) | Adv |
| `EX-047` | **Cross-Platform Lookup Cache (Win + Mac)** | `Scripting.Dictionary` on Windows guarded by `#If Mac Then` pure-VBA `Collection`/class fallback | Adv |
| `EX-048` | **`Worksheet_Change` Auto-Timestamp & Audit** | Stamp Created/Modified date & user on edit with `EnableEvents=False` recursion guard | Int |
| `EX-049` | **Unicode/Arabic-Safe `ChrW` & `ADODB.Stream`** | Pure-ASCII `.bas` emitting UTF-8 ERP CSVs (no `????` mojibake) + `Strings` localization sheet | Adv |
| `EX-050` | **OneDrive-Safe Timestamped PDF Batch Exporter** | `modExportPDF.bas` detecting `https://` AutoSave URLs and saving cleanly to local Documents | Int |

### `excel-vba-userforms-and-crud-apps` (`8` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-051` | **Full CRUD `ListObject` UserForm** | Create, Read, Update, Delete + `First`/`Prev`/`Next`/`Last` backed by `modCRUDAndSearch.bas` | Adv |
| `EX-052` | **Live As-You-Type `ListBox` Search** | `TextBox_Change` filtering `Variant` array rows instantaneously across multiple columns | Adv |
| `EX-053` | **Modern Flat-UI Login & Splash UserForm** | Borderless canvas, flat `Label` buttons, masked password, salted hash check, `AuditLog` entry | Adv |
| `EX-054` | **`MultiPage` SPA-Style Company Window** | `fmTabStyleNone` pages driven by flat LTR/RTL sidebar buttons with zero workbook flicker | Adv |
| `EX-055` | **Hover Micro-Interactions & Click Press FX** | `MouseMove` color lift + subtle reset container handler + disabled/busy state cues | Adv |
| `EX-056` | **Live Status Toast & Smooth Progress Bar** | Docked success/warning/error banner + dual-`Label` animated percentage bar with batched `DoEvents` | Int |
| `EX-057` | **Dynamic Product/Employee Image Preview** | Load image thumbnail from relative `Assets/` folder with missing-file placeholder guard | Int |
| `EX-058` | **One-Click Printable Receipt / Invoice Trigger** | Push UserForm line items → formatted `Invoice` print sheet → export PDF receipt & clear cart | Adv |

### `excel-office-scripts-and-power-automate` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-059` | **Zero-Macro Report Auto-Formatter (`.osts`)** | `Automate > Record Actions` → TypeScript styling table, totals & KPI header on Excel Web | Int |
| `EX-060` | **Nightly Completed-Task Archiver** | Power Automate scheduled flow running Office Script moving `"Done"` rows to `Archive` table | Adv |
| `EX-061` | **Personalized Email Digest Dispatch** | Flow reading `Excel Table` rows → sending customized emails/PDFs via Outlook (`ku0NM9jhp-A`) | Int |
| `EX-062` | **Microsoft Forms → Live Excel Tracker** | Trigger appends validated survey responses into SharePoint-hosted `tblResponses` automatically | Beg |
| `EX-063` | **JSON API Webhook Ingestion Script** | TypeScript `function main(workbook, payload: string)` writing structured JSON into Excel Tables | Adv |
| `EX-064` | **VBA-to-Office-Scripts Migration Audit** | Score every macro by Web need, Events, UserForms & local COM to pick right modernization path | Int |

---

## 5. Domain 3 — Formulas, Cleaning, Power Query & Stats (`24` Entries)

### `excel-formulas-dynamic-arrays-and-lambda` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-065` | **Formula-Driven Mini-Pivot (`GROUPBY`/`PIVOTBY`)** | Instant spilling executive summaries replacing static Pivot refreshes (`mCJzhCxEQlM`) | Adv |
| `EX-066` | **Multi-Criteria Dynamic Search Report** | `FILTER` + `SORT` + `UNIQUE` + `#` spill reference updating live from a search box | Int |
| `EX-067` | **Reusable `LET` + `LAMBDA` Business Functions** | Named custom helpers (e.g., `VAT_SPLIT`, `AR_AGING_BUCKET`, `NET_MARGIN`) with zero helper cols | Adv |
| `EX-068` | **Multi-Sheet Consolidation via `VSTACK`** | Stack 12 monthly sheets dynamically with `TOCOL`/`WRAPROWS` reshaping (`qNz35j5ZevQ`) | Int |
| `EX-069` | **`XLOOKUP` Two-Way & Approximate Tiering** | Replace fragile `VLOOKUP` with reverse search, `if_not_found`, and tax-bracket matching | Int |
| `EX-070` | **Financial & Date-Logic Formula Pack** | `PMT`, `NPV`, `IRR`/`XIRR`, `NETWORKDAYS.INTL` (Fri–Sat weekend support!), `EOMONTH` | Int |

### `excel-data-cleaning-and-tables` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-071` | **Invisible-Junk Scrubber** | `TRIM(CLEAN(SUBSTITUTE(A2, CHAR(160), " ")))` fixing pasted web/ERP whitespace bugs | Beg |
| `EX-072` | **Arabic Text Normalizer** | Unify Alef variants, Ya/Alef Maksura, strip Tatweel (`ـ`) before `XLOOKUP`/Duplicate matching | Int |
| `EX-073` | **Fill-Down Blank Merged Export Rows** | `Go To Special > Blanks` → `=A2` → `Ctrl+Enter` → Paste Values repairing ERP subtotal exports | Beg |
| `EX-074` | **Text-to-Date / Number Rescue** | Fix EU/US date flips via `Text to Columns` Step 3 (`DMY`/`MDY`) + `VALUE`/`DATEVALUE` checks | Int |
| `EX-075` | **`Flash Fill` Pattern Splitter (`Ctrl+E`)** | Instant first/last name, invoice code, and phone cleanup without complex regex formulas | Beg |
| `EX-076` | **Structured `Ctrl+T` Table Governance** | Auto-expanding formulas, slicers, total row & zero-broken-range downstream chart sources | Beg |

### `excel-power-query-etl-and-m-code` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-077` | **Combine Folder of Monthly CSV/XLSX Files** | Filter out `~$` lock temp files + promote headers once + `Refresh All` in 1 click | Int |
| `EX-078` | **Messy Accounting / SAP Export Cleaner** | Remove top junk rows, fill down accounts, unpivot month columns (`TjGbOoKvZ7M` pattern) | Int |
| `EX-079` | **Refreshable PDF-to-Excel Statement Parser** | `Get Data > From PDF` pulling recurring bank/vendor tables into structured ledgers | Int |
| `EX-080` | **Star Schema Normalization (`~75%` Size Cut)** | Split wide flat files into `Fact_Sales` + `Dim_Product`/`Dim_Customer` loaded to Data Model | Adv |
| `EX-081` | **Dynamic Cell-Driven Parameter Query** | `Drill Down` parameter cell feeding SQL/Folder filters safely without opening PQ Editor | Adv |
| `EX-082` | **3M+ Row Big-Data Model Bypass** | Load `>1,048,576` rows as `Only Create Connection` + `Add to Data Model` straight to PivotTable | Adv |

### `excel-statistics-and-megastat-addin` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-083` | **`MegaStat.xlam` Permanent Install & LTR Fix** | Extract from archive, `Unblock`, enable macros, switch AR Excel Display + Direction to LTR | Beg |
| `EX-084` | **Descriptive & Frequency Distribution Pack** | Mean, median, IQR, skewness, histogram bins & boxplots (`ToolPak` + `MegaStat`) | Beg |
| `EX-085` | **Hypothesis Testing & Plain-English `p-value`** | 1/2-sample *t*-tests, paired tests, Chi-Square & One-Way ANOVA decision checklists | Int |
| `EX-086` | **Correlation Matrix & Multiple Regression** | `R²`, adjusted `R²`, residual checks & multicollinearity screening (`Data Analysis` add-in) | Int |
| `EX-087` | **Break-Even & Mix Optimizer (`Solver`)** | Multi-constraint profit/cost optimization solving what single-variable `Goal Seek` cannot | Int |
| `EX-088` | **Seasonal Forecast Sheet with Confidence Bands** | `Data > Forecast Sheet` producing ETS upper/lower bounds (`j22tLUQQDh4` pattern) | Beg |

---

## 6. Domain 4 — Dashboards, Charts & Micro-UX (`18` Entries)

### `excel-pivot-tables-data-model-and-dax` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-089` | **Power Pivot Star Schema & DAX Measures** | `CALCULATE`, `SUMX`, `DIVIDE`, `RELATED`, `YTD`/`MoM %` across multi-million-row models | Adv |
| `EX-090` | **Camouflaged Borderless Slicer Bar** | Custom Slicer Style removing frame, header & scrollbar artifacts (`TeachExcel` 4-tip recipe) | Int |
| `EX-091` | **Multi-Pivot `Report Connections` Hub** | One Date Timeline + 3 Slicers filtering 6 PivotCharts simultaneously in 1 click | Int |
| `EX-092` | **`GetPivotData`-OFF & Fixed-Width Lock** | Prevent layout collapse on refresh + allow clean relative KPI cell formulas | Beg |
| `EX-093` | **`Calculated Items` & Top-N Executive Views** | Variance rows inside PivotTables + dynamic Top-10 customers/SKUs with "Others" bucket | Int |
| `EX-094` | **Clean Executive Pivot Replacement Styling** | Turn off Classic clutter, hide PivotChart field buttons, tabular layout + repeat labels | Beg |

### `excel-charts-visuals-and-mckinsey-graphics` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-095` | **McKinsey Multi-Ring Radial Bar Chart** | Stacked Doughnut + `100 - Value` transparent remainder series + dynamic callout labels | Adv |
| `EX-096` | **Economist-Style Editorial Variance Chart** | Top accent rule, direct data labels, action title, muted gray benchmarks + 1 focal hue | Int |
| `EX-097` | **Financial Waterfall Bridge (Rev → Net Profit)** | Native Waterfall or Pivot-backed stacked helper bridge showing positive/negative drivers | Int |
| `EX-098` | **KPI Speedometer / Bullet Target Gauge** | Half-doughnut RAG zones + dynamic scatter needle rotating smoothly with `% of Target` | Adv |
| `EX-099` | **100% Stacked Progress Bar & Heatmap Grid** | `Gap Width 0%` progress bars + conditional-formatted Cohort/Retention/Schedule heatmap | Int |
| `EX-100` | **Dynamic Bar Gantt & Milestone Timeline** | Stacked horizontal bar (`Start` hidden + `Duration` visible) with live "Today" vertical line | Int |

### `excel-interactive-dashboards-and-micro-ux` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-101` | **Executive Regional Sales & Margin Cockpit** | 4 KPI Hero cards, Delta arrows (`▲/▼`), Region bar, Trend line, Top-SKUs table | Int |
| `EX-102` | **Live Camera Tool Linked Snapshot Panel** | Dynamic floating picture updating live from protected `Calc_KPIs` card layout | Int |
| `EX-103` | **No-Macro Checkbox Daily Activity Tracker** | Native Checkboxes/Form Controls + `% Done` inline bar + conditional strikethrough | Beg |
| `EX-104` | **Dynamic Chart Title & Unit Toggle** | Switch `Revenue / Profit / Units` dropdown → updates chart data, axis format & headline | Int |
| `EX-105` | **Split-Screen Frozen Comparison View** | `View > New Window + Arrange Side by Side` or Freeze Panes comparing distant periods | Beg |
| `EX-106` | **Live Excel-to-PowerPoint Executive Bridge** | Copy chart → `Use Destination Theme & Link Data` feeding recurring board decks automatically | Int |

---

## 7. Domain 5 — Business Apps, Financial Modeling, Sheets, Audit/MCP & AI/Python (`42` Entries)

### `excel-accounting-inventory-pos-and-hr-apps` (`8` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-107` | **Double-Entry General Ledger & Trial Balance** | COA codes + Journal + live `ROUND(SUM(Debit)-SUM(Credit),2)=0` `"BALANCED"` check | Int |
| `EX-108` | **Automated 3-Statement Pack (P&L / BS / CF)** | Dynamic `SUMIFS` mapping COA categories → Income Statement, Balance Sheet (`A=L+E`) & Cash Flow | Adv |
| `EX-109` | **Bank & Supplier Reconciliation Engine** | Fuzzy/exact amount+date match formula flagging timing differences & missing entries | Int |
| `EX-110` | **VAT / E-Invoice Preparation Workbook** | Tax-rate split (`0%`, `5%`, `15%`), net/VAT/gross checks, exportable return summary | Int |
| `EX-111` | **Inventory Control with Reorder Alerts** | `Available = InHand - Sold`, `IF(Available<=Reorder, "REORDER", "OK")` + red CF + WAC/FIFO | Int |
| `EX-112` | **Point of Sale (POS) Billing & Receipt App** | Barcode/SKU lookup, cart subtotal/tax/discount, stock deduction & PDF thermal/A4 receipt | Adv |
| `EX-113` | **Payroll, Attendance & Overtime Calculator** | Shift grid, Fri–Sat/weekend logic, deductions, payslip print view & leave tracker | Int |
| `EX-114` | **Equipment Maintenance CMMS Tracker** | Work orders, preventive schedule calendar, downtime KPIs & spare-parts usage log | Adv |

### `excel-erp-odoo-zoho-migration-and-bridge` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-115` | **Odoo Import Master Template Pack** | Validated UTF-8 CSVs for COA, Partners, Products, Inventory Adjustments & Opening Journals | Adv |
| `EX-116` | **Zoho Books & Inventory Migration Sheets** | Exact SKU, UoM, Composite Items, Branches, Tax/VAT & Opening Balance staging templates | Adv |
| `EX-117` | **SAP / Onyx Pro / ERPNext Staging Cleaner** | Map legacy item codes, strip leading-zero losses, normalize Arabic UTF-8 (BOM vs no-BOM) | Adv |
| `EX-118` | **QuickBooks / Xero Chart-of-Accounts Mapper** | Old-code → New-code crosswalk with orphan check (`XLOOKUP`) & zero-sum validation | Int |
| `EX-119` | **Post-Import Trial Balance Reconciliation** | Compare Excel cutover TB vs. exported ERP TB line-by-line flagging `$0.01` rounding drift | Int |
| `EX-120` | **Excel → ERP Outgrowth Scorecard** | Quantitative checklist (users, SKU count, audit trails, multi-branch VAT) deciding cutover timing | Int |

### `excel-google-sheets-and-apps-script` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-121` | **SQL-Style Multi-Sheet Dashboard (`QUERY`)** | `QUERY` + `IMPORTRANGE` pulling live branch sheets into one executive Google Sheet | Int |
| `EX-122` | **Apps Script Custom Menu & PDF Emailer** | `onOpen()` menu generating PDF invoice blob → sending via `MailApp`/`GmailApp` | Adv |
| `EX-123` | **HTML Web-App Data Entry Form & Dashboard** | `HtmlService` modal/web app backed by Google Sheets (`wMBeXU3Kmeg` / `VjIYVhU-QlA`) | Adv |
| `EX-124` | **`n8n` / Webhook Live Automation Bridge** | Apps Script `onEdit`/time trigger pushing order rows to `n8n` / Gmail / Telegram (`HdU_jOthCDc`) | Adv |
| `EX-125` | **No-Code Mobile Field App (`AppSheet`)** | Expose inventory/sales Google Sheet as mobile barcode-scanning app with role filters | Int |
| `EX-126` | **Excel ↔ Google Sheets Parity & Migration Kit** | Convert `VBA`→`Apps Script`, check `ARRAYFORMULA`, `SPARKLINE`, `LOCALE` & RTL direction | Int |

### `excel-ai-copilot-python-and-openpyxl` (`6` Entries)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-127` | **M365 Copilot & `=COPILOT()` Triage** | Summarize feedback, categorize expenses & draft insights safely inside Tables | Int |
| `EX-128` | **Python in Excel (`=PY()`) Analytics Pack** | `pandas` cohort joins, statistical correlation heatmaps & `seaborn` charts inside grid cells | Adv |
| `EX-129` | **Excel AI Agent Mode Audit Loop** | Multi-step formula/table generation with mandatory human diff check on numbers & totals | Int |
| `EX-130` | **Headless `openpyxl` Company UI Builder** | Generate branded RTL/LTR `.xlsx` shells with Tables, live formulas, charts & validations in CI | Adv |
| `EX-131` | **`xlsxwriter` High-Speed Formatted Exports** | Stream 100k+ row styled executive reports with sparklines & CF rules in seconds | Adv |
| `EX-132` | **AI Formula/VBA Auditor & Prompt-Injection Guard** | Inspect untrusted sheets strictly as *data* (never execute blind AI VBA or leaked formulas) | Int |

### `excel-financial-modeling-and-valuation` (`8` Entries — Skill #22)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-133` | **Integrated 3-Statement Operating Model** | Driver-linked IS, BS & Cash Flow with live `Assets - (L + E) = 0` check row & `Inputs` separation | Adv |
| `EX-134` | **DCF Valuation & WACC Schedule** | Unlevered FCF, CAPM WACC, mid-year discounting, Gordon Growth + Exit Multiple Terminal Value | Adv |
| `EX-135` | **LBO Sources & Uses + Debt Sweep** | Transaction fee waterfall, cash-available-for-debt-service sweep, revolver plug & IRR/MOIC | Adv |
| `EX-136` | **Circular-Reference Interest Toggle Switch** | Named `Circ_Switch` (`0`/`1`) flipping average-debt vs. beginning-debt interest safely without crashes | Adv |
| `EX-137` | **1D / 2D Sensitivity Data Tables** | `WACC × Terminal Growth` and `Price × Volume` valuation matrices with conditional heatmap bands | Int |
| `EX-138` | **SaaS ARR / MRR / NRR / Cohort Model** | New/Expansion/Contraction/Churn waterfall, LTV/CAC, Magic Number & logo-retention cohort grid | Adv |
| `EX-139` | **Trading Comps & Football-Field Summary** | EV/Revenue & EV/EBITDA peer multiples (`MEDIAN`/`QUARTILE`) feeding floating valuation range bars | Adv |
| `EX-140` | **CFO 4-Color Convention & Sharia-Safe Mode** | Blue inputs / Black formulas / Green cross-sheet / Red-header external links + zero-interest funding variant | Int |

### `excel-audit-and-mcp-workbook-control` (`8` Entries — Skill #23)
| ID | Idea / Pattern | Key Mechanism | Level |
| :--- | :--- | :--- | :---: |
| `EX-141` | **3-Scope Forensic Workbook Audit** | Structured `Selection` → `Sheet` → `Full Model` scan inspired by `anthropics/financial-services` `audit-xls` | Adv |
| `EX-142` | **Buried Hardcode & Pasted-Over Formula Detector** | Highlight `=SUM(...) + 1250`, literal constants inside calc rows & inconsistent horizontal formula breaks | Int |
| `EX-143` | **Off-by-One `SUM` & Unit/Scale Drift Check** | Catch truncated subtotal ranges, mixed `000s` vs. raw units & sign-convention reversals | Int |
| `EX-144` | **Hidden Asset & Broken External Link Inventory** | Report all `xlSheetHidden`/`xlSheetVeryHidden` tabs, broken `[Book1.xlsx]` links & volatile chains | Int |
| `EX-145` | **Safe `defusedxml` OOXML ZIP Inspection** | Parse `.xlsx`/`.xlsm` XML safely against XXE/zip-bomb payloads before running untrusted automation | Adv |
| `EX-146` | **Dual-Engine Recalc (COM vs. LibreOffice)** | Verify cached values via Windows Excel COM or Linux/CI headless LibreOffice `soffice` `recalc.py` | Adv |
| `EX-147` | **Excel MCP Server Selection & Wiring Matrix** | Choose `haris-musa` (headless `openpyxl`), `negokaz` (Win/VBA/screenshot), `jonemo` (light R/O), or `xlwings` (live COM) | Adv |
| `EX-148` | **Zero-Office `OfficeCLI` & Write-Safety Guards** | Pair `iOfficeAI/OfficeCLI` headless ops with backups, diff receipts & prompt-injection isolation | Int |
