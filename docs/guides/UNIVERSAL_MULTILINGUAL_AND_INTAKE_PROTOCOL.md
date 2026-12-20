# Universal Multilingual, Interactive Intake & Craft Protocol

Engineering specification governing all **28 AI Agent Skills** in **`excel-agent-skills` (`v1.3`)** (`1` Master Studio Orchestrator + `27` Granular `excel-*` Specialist Skills).

This protocol guarantees three non-negotiable standards across every workbook, Company Interface app shell, VBA macro, UserForm, Office Script, Power Query M pipeline, statistical analysis, dashboard, ERP migration CSV, Google Sheet, and `openpyxl` build:

1. **Universal Any-Language Execution** — Native operation in any human language, script, and Excel regional locale worldwide (LTR, RTL, CJK, Indic, BiDi).
2. **Mandatory Company Discovery Hard Gate (STOP & Ask First)** — Ask the 10-dimension company interview and **WAIT** for user answers before calling specialists or creating files (skip ONLY if the user explicitly says *"use defaults"* / *"just build it"*).
3. **Anti-AI-Slop Craft & Verification Contract** — Executive spreadsheet craft standards eliminating broken formulas, `###` overflow, mojibake, raw default charts, and unsafe macros.

---

## 1. Universal Any-Language Execution

Every repository file is authored in canonical English for universal portability and unambiguous formula/Ribbon syntax, yet every skill **must converse, interview, plan, and build natively in the exact language the user writes in** (unless another output language is explicitly requested).

### 1.1 Script Direction & Excel Adaptation Matrix

| Script Family | Representative Languages | Sheet Direction | Layout & Mirroring Rules | Safe Excel Fonts (Cross-Platform) | Special Excel / VBA Constraints |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **LTR Latin & European** | English, Spanish, French, German, Portuguese, Italian, Dutch, Polish, Turkish, Vietnamese | Left → Right (`rightToLeft = False`) | Sidebar in `A:C` renders **left**; KPIs flow L→R; progress bars grow L→R | `Segoe UI`, `Aptos`, `Calibri`, `Arial` | Watch `,` vs `;` formula list separator & decimal comma (`1.234,56`)! |
| **LTR Cyrillic & Greek** | Russian, Ukrainian, Bulgarian, Serbian, Greek | Left → Right | Standard LTR grid; add `+10%` width buffer for wider uppercase headings | `Segoe UI`, `Aptos`, `Arial`, `Liberation Sans` | Export ERP CSVs in UTF-8 (no ANSI loss) |
| **RTL Cursive & Abjad** | Arabic, Persian (Farsi), Urdu, Pashto | **Right → Left** (`DisplayRightToLeft = True`) | **Mirror entire UI:** `A:C` sidebar automatically renders on the **RIGHT**; `ReadingOrder = xlRTL`; right-align prose; keep tables flowing R→L | `Segoe UI`, `Arial`, `Calibri`, `Tahoma`, `IBM Plex Sans Arabic`, `Cairo` | **NEVER** hardcode Arabic literals in `.bas` VBA — use `Strings` sheet or `ChrW(&HXXXX)`; double-check MegaStat **LTR** requirement! |
| **RTL Non-Cursive** | Hebrew, Yiddish | **Right → Left** (`DisplayRightToLeft = True`) | Mirror sidebar, headers, arrows & column flow identically to Arabic | `Segoe UI`, `Arial`, `Heebo`, `Noto Sans Hebrew` | Isolate embedded LTR formulas, SKUs & URLs |
| **CJK (Ideographic / Syllabic)** | Chinese (SC/TC), Japanese, Korean | Horizontal LTR | Increase row height by **`1.25×–1.4×`** (`>= 20 pt` data rows) to stop vertical clipping; widen cols `+15–20%` | `Microsoft YaHei`, `Microsoft JhengHei`, `Yu Gothic`, `Malgun Gothic`, `Noto Sans CJK` | Verify `UTF-8` BOM when opening CSVs on Windows Excel; avoid ANSI CSV |
| **Indic & SE Asian Abugidas** | Hindi, Bengali, Tamil, Telugu, Thai, Khmer | Horizontal LTR | Increase row height by **`1.25×–1.35×`** for stacked vowel marks/tone markers | `Nirmala UI`, `Leelawadee UI`, `Noto Sans Devanagari`, `Noto Sans Thai` | Avoid tight `Wrap Text` row heights; test PDF export visually |

---

### 1.2 Formula Separators, Function Names & Regional Locale Matrix

One of the #1 real-world causes of broken Excel files shared internationally is **regional list/decimal separators**.

| Region / Locale | Decimal Sep. | Thousands Sep. | Formula Arg. Separator | Array Row / Col Sep. | Paper Size | Weekend (`NETWORKDAYS.INTL`) |
| :--- | :---: | :---: | :---: | :---: | :---: | :--- |
| **US / UK / CA / AU** (`en-*`) | `.` | `,` | **`,`** | `;` / `,` | `Letter` (US/CA) · `A4` (UK/AU) | `1` (Sat–Sun) |
| **EU / LATAM / Brazil** (`de`, `fr`, `es`, `it`, `pt`, `nl`) | `,` | `.` or ` ` | **`;`** | `;` / `\` | **`A4`** | `1` (Sat–Sun) |
| **MENA / Arab World** (`ar-SA`, `ar-AE`, `ar-EG`, `ar-JO`, etc.) | `.` *(common in biz)* or `٫` | `,` or `٬` | **`,` or `;`** *(varies by Windows region!)* | varies | **`A4`** | **`7` (Fri–Sat)** or **`11` (Sun only)** or `1` (Sat–Sun) |
| **East Asia** (`zh-CN`, `ja-JP`, `ko-KR`) | `.` | `,` | **`,`** | `;` / `,` | **`A4`** | `1` (Sat–Sun) |

**Mandatory Engineering Rule for Formulas:**
1. **Always write canonical English US-syntax formulas inside `.xlsx` XML / `openpyxl` / VBA `.Formula`** (e.g., `=IF(A2<=B2,"REORDER","OK")`, comma `,` arguments) — Excel automatically translates both function names (`IF` → `SI`/`WENN`) and separators (`,` → `;`) upon opening on any regional PC!
2. **Never use `.FormulaLocal` in portable VBA** — it breaks immediately on a colleague's different OS language.
3. **In chat explanations for non-English Excel users**, show canonical English formula first and explicitly add a 1-line locale note if their OS uses `;` semicolons (`=IF(A2<=B2; "REORDER"; "OK")`).

---

### 1.3 Unicode, CSV & BiDi Rules (Excel, VBA, Google Sheets & ERP)

1. **Pure-ASCII VBA Source (`.bas` / `.cls` / `.frm`):** Never embed non-ASCII characters directly in `.bas` code (VBE ANSI code pages turn Arabic/CJK/Cyrillic into `????`). Load UI labels from an `xlSheetVeryHidden` **`Strings`** localization table (`Key | en | ar | ...`), or construct short strings with **`ChrW(&HXXXX)`**.
2. **CSV Encoding Hygiene (Odoo / Zoho / SAP / Onyx Pro):**
   - Opening Arabic/CJK CSV by double-clicking in **Windows Desktop Excel**: save as **`UTF-8 with BOM`** (`utf-8-sig` in Python).
   - Uploading CSV into strict **ERP / Odoo / Zoho / PostgreSQL / Linux scripts**: verify whether the importer expects **`UTF-8 without BOM`** (so the header cell `"account_code"` doesn't silently become `"\ufeffaccount_code"`!).
   - Never use VBA's legacy `Open ... For Output` for non-ASCII text — use late-bound **`ADODB.Stream`** with `Charset = "utf-8"`.
3. **BiDi Mixed-Script Safety:** Whenever mixing RTL sentences (Arabic/Hebrew) with LTR SKUs, IBANs, invoice codes, Excel formulas, or URLs:
   - Keep formulas, SKUs, and account codes in **their own dedicated LTR columns** (`ReadingOrder = xlLTR`, left-aligned or center-aligned).
   - Wrap inline LTR codes inside RTL prose cells with Unicode isolates (`U+2066` LRI … `U+2069` PDI).
4. **Numerals & Dates:**
   - Default to **Western digits (`0-9`)** for financial, accounting, ERP, and international dashboards unless the user explicitly asks for localized Arabic-Indic digits (`٠-٩`).
   - Prefer unambiguous **`YYYY-MM-DD`** (`ISO-8601`) or **`dd-MMM-yyyy`** in shared multi-country ledgers to eliminate `04/07/2026` (April 7 vs. July 4) disasters!
5. **Identifiers & Leading Zeros:** Always format phone numbers, barcodes, national IDs, tax numbers, ZIP codes, and long SKUs (`>11` digits) as **Text (`@`)** — never General — to prevent `1.23E+15` scientific truncation and stripped leading zeros.
6. **Canonical English Ribbon Paths:** Cite exact English Microsoft Excel UI anchors in backticks (e.g., ``Data > Get Data > From File > From Folder`` or ``Page Layout > Sheet Options > Sheet Right-to-Left``) paired with explanations in the user's language. Never guess unverified translated menu labels.
7. **Arabic Normalization Before Lookups/Dedupes:** When matching Arabic company/customer names, normalize `أ / إ / آ → ا`, `ى → ي`, strip Tatweel (`ـ`), and optionally standardize `ة/ه` carefully inside a **helper matching column** (never overwrite legal invoice names!).
8. **Statistical Add-in Exception (`MegaStat`):** KAU `STAT 110` / English `MegaStat` coursework requires **both** Office Display Language = `English` **and** `File > Options > Advanced > Display > Default direction = Left-to-right` (separate settings, restart Excel after each!).

---

## 2. Mandatory Company Discovery Hard Gate (STOP & Ask First!)

**HARD GATE:** Before designing tabs, writing formulas, calling specialist skills, or generating any `.xlsx`/`.xlsm`/`.bas`/`.py` file, you **MUST** gather company & system context using the **10-Dimension Company Discovery Questionnaire** (see ready-to-send AR/EN templates in [`master-intake-and-routing-matrix.md`](../../skills/excel-studio-orchestrator/references/master-intake-and-routing-matrix.md)) and **STOP to wait for the user's reply**.

### 2.1 The 2-Round Maximum Rule
- **Round 1 (Mandatory unless skipped):** Send the concise 10-item Company Discovery block in **one scannable message** in the user's language (short lines + recommended sector presets).
- **Round 2 (Conditional only):** Ask **at most 2–3 surgical follow-ups** ONLY when Round 1 exposes conflicts, missing Chart of Accounts / legacy schemas, or VBA vs. Web trade-offs.
- **Zero Interrogation Loops:** Never exceed 2 rounds. Declare minor defaults transparently in the Pre-Build Confirmation Brief and start building.

### 2.2 The 10 Mandatory Company Discovery Dimensions
1. **Company Identity, Sector, Size & Branches:** Name, sector preset (`Retail/POS`, `Trading`, `Contracting`, `Manufacturing`, `Clinic`, `Restaurant`, `SaaS/Services`, `Accounting Firm`), headcount, single vs. multi-branch/warehouse.
2. **Country, Currency, Tax/VAT & Weekend:** Operating country, currency (single/multi), VAT rate & e-invoice regime (`ZATCA`/`ETA`/`EU VAT`/none), FY start, weekend (`Fri–Sat` vs `Sat–Sun`).
3. **Accounting Standard, Basis & COA:** `IFRS` / `US GAAP` / `SOCPA` / cash-book; Accrual vs. Cash; existing COA or fresh `1xxx–5xxx`; EOSB / depreciation needs.
4. **Users, Roles & Skill Level:** `Owner`, `Accountant`, `Data Entry Clerk`, `Warehouse`, `Viewer` + Excel proficiency.
5. **Data Entry Volume, Sources & Legacy Files:** Rows/mo (`<5k`, `5k–100k`, **`>1M` -> Data Model**), channels (form, barcode, CSV/PDF, bank), legacy imports.
6. **Platform, Macros, Web, Mac & OneDrive:** Windows Excel 365 vs. older vs. Mac/Web/OneDrive; `.xlsx` no-VBA vs. `.xlsm` VBA vs. Office Scripts vs. Google Sheets.
7. **Language, RTL, Brand Colors & Logo:** Primary/bilingual languages (`LTR`/`RTL`/`CJK`), `0-9` digits default, corporate HEX palette, logo file.
8. **Exact Modules & Executive KPIs:** Exact tabs (`GL/TB`, `P&L/BS/CF`, `AR/AP`, `VAT`, `Inventory`, `POS`, `Payroll/EOSB`, `DataEntry QA`, `Financial Model`) + top 4–6 KPIs.
9. **Security, Passwords, Audit Trail & Backup:** Protected forms, `xlSheetVeryHidden` UX role gating, immutable audit log (`Who/When/Old->New`), backup policy.
10. **Deliverables, Print & Verification:** Files (`.xlsx`/`.xlsm`/`.bas`/`.osts`/UTF-8 `.csv`/`.pdf`), paper (`A4` vs `Letter`), COM zero-error + `Dr=Cr` QA.

### 2.3 Explicit Fast-Track Skip Rule
Skip the questionnaire **ONLY** when the user explicitly states **"use defaults"**, **"use recommended defaults"**, **"skip questions"**, **"just build it"**, or **"استخدم الافتراضيات"**. Emit the locked Pre-Build Brief declaring every chosen default transparently, then build immediately.

### 2.4 Pre-Build Confirmation Brief Template

```markdown
### Pre-Build Excel Technical Brief
- **Deliverable & Audience:** <app/report type, tab count, role model, core outcome>
- **Language / Locale / Print:** <lang · LTR|RTL|CJK · sep ,|; · currency · A4|Letter · weekend>
- **Platform & Automation:** <.xlsx no-VBA | .xlsm VBA | Office Scripts | Google Sheets | openpyxl>
- **Palette & Fonts:** Canvas `#______` · Card `#______` · Sidebar `#______` · Accent `#______` · Font `<name>`
- **Data Architecture:** <4-layer tabs · Ctrl+T tables · Data Model y/n · volume>
- **Security & Fallback:** <protection · xlSheetVeryHidden y/n · escape hatch / Web fallback>
- **Verification Gate:** <COM PDF/PNG check · 0 formula errors · TB balanced · UTF-8 CSV check>
- **Active Skill Route:** <orchestrator + specialist excel-* chain>
```

---

## 3. Anti-AI-Slop Craft & Verification Contract

### 3.1 Explicitly Banned Anti-Patterns
- **Banned Aesthetic Slop:** Default Excel bright-blue/orange rainbow tables, thick black all-cell borders, gridlines left ON inside dashboard/UI tabs, neon-cyan glowing dark-mode slop.
- **Banned Structural Slop:** Merging cells inside raw data tables (`Ctrl+T` zones), hardcoding numbers inside formulas, dumping formulas on raw import tabs, leaving `Sheet1`/`Sheet2` unnamed, forgetting `###`-safe column widths.
- **Banned Macro & Security Slop:** Missing `Option Explicit`, cell-by-cell VBA loops over thousands of rows, `On Error Resume Next` hiding corruption, leaving `ScreenUpdating=False` / Ribbon hidden on crash, raw Arabic literals in `.bas`, unconditional `Scripting.Dictionary` breaking Mac, plaintext passwords in hidden sheets, telling users to blindly "Enable All Macros".
- **Banned Accounting / ERP Slop:** Unbalanced double-entry journals without a live `Debits - Credits = 0` check, scientific-notation IDs/phones, ANSI-encoded Arabic CSVs, importing Excel formulas directly into ERP staging CSVs (must be clean values!).

### 3.2 Required Studio Craft Standards
- **Intentional Light Executive Polish:** Crisp `#F8FAFC` canvas, `#FFFFFF` cards with `0.5 pt` `#E2E8F0` borders, `#0F172A` LTR/RTL sidebar, one disciplined focal accent (`#185C37` or brand hex), `>= 4.5:1` contrast, Okabe-Ito colorblind-safe chart series.
- **Formula Honesty & Portability:** Canonical US-English formula syntax in files, structured `Ctrl+T` refs, `IFERROR` divisors, dynamic arrays or Power Pivot DAX instead of fragile volatile chains (`INDIRECT`/`OFFSET`).
- **One-Page Print Readiness:** Explicit `Print Area`, `A4`/`Letter`, `Landscape`/`Portrait`, `Print Titles`, and mandatory `Ungroup` reminder after grouped sheet printing.
- **Graceful Degradation:** Every `.xlsm` Company Interface states clearly how it behaves on Excel Web / macros-off and never strands the user with hidden Excel chrome.

### 3.3 Mandatory Post-Build Verification Gate

| Artifact Type | Mandatory Verification Gate |
| :--- | :--- |
| **Workbook (`.xlsx` / `.xlsm`)** | Recalculate via Excel COM (clean `try/finally`, zero orphan `EXCEL.EXE`) → verify **`0`** `#REF!`/`#DIV/0!`/`#VALUE!`/`#NAME?`/`#N/A`/`#NUM!`/`#SPILL!` errors → export PDF → render PNG & visually inspect for `###`, clipping, chart overlaps, contrast, and RTL mirroring |
| **Accounting / Inventory Tabs** | Confirm `ROUND(SUM(Debit)-SUM(Credit),2)=0` (`BALANCED`), `A=L+E` balance check, live `REORDER` alerts trigger properly, no formula overwrites on input rows |
| **VBA Modules (`.bas` / `.frm`)** | Pure ASCII syntax (`ChrW` / `Strings` for Unicode), `Option Explicit`, speed/event/chrome restore in `CleanExit:`, OneDrive `http` path guard, Win/Mac Dictionary guard, zero hardcoded secrets/paths |
| **Office Scripts / Apps Script** | Type-clean TypeScript / JS, zero hardcoded API keys or tokens, dry-run logic check, Excel-Web / `onEdit` trigger limits documented |
| **ERP Import CSVs (Odoo/Zoho/SAP)** | Verify exact column schema, UTF-8 (BOM vs no-BOM per target), zero scientific-notation SKUs/phones, zero formulas, row-count + sum-check reconciliation |
| **PDF / Markdown Guides** | Confirm `%PDF-` header & `>50 KB`, visual page inspection (no broken Arabic glyphs — native RTL HTML→Edge/Chrome or Word COM!), zero broken links, zero secrets |

---

## 4. Cross-Skill Routing Contract
- **Focused single task?** Invoke the single matching `excel-*` specialist directly (it runs a compact 5–6 question intake + Craft Gate).
- **Multi-domain or ambiguous request?** Enter through **[`excel-studio-orchestrator`](../../skills/excel-studio-orchestrator/SKILL.md)** first so one locked brief governs all downstream specialists cleanly.
- See **[`SKILLS_ARCHITECTURE_MATRIX.md`](SKILLS_ARCHITECTURE_MATRIX.md)** for all **28 skills**, end-to-end workflows, and decision table.
