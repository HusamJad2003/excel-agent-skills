# Company Interface UI Blueprint (Desktop-App Shell Inside Excel)

Complete architectural specification for turning a Microsoft Excel workbook (`.xlsx` no-macro **or** `.xlsm` macro-enabled) into a clean, executive, desktop-app-like **Company Operating Interface** supporting **LTR**, **RTL (Arabic/Hebrew/Persian/Urdu)**, **Dark & Light palettes**, role-based navigation, and one-click PDF reporting.

> **Live Reference Implementation:** Inspect `templates/Excel_Company_Interface_Showcase.xlsx` (7-tab live formula `.xlsx` demo including `Home`, `Dashboard`, `DataEntry`, `Inventory`, `Accounting`, `ArabicRTL`, `Transactions`) and the companion VBA modules in `templates/vba_modules/`. Deep technical code patterns live in [`../research/excel-company-ui-and-macro-patterns.md`](../research/excel-company-ui-and-macro-patterns.md).

---

## 1. Visual Wireframe Architecture (LTR vs. Mirrored RTL)

Every visible UI sheet locks **off** gridlines (`DisplayGridlines = False`), removes clutter, and uses a disciplined **3-Zone App Shell** on a `16:9` widescreen-proportioned canvas (`Columns A:P`, `Rows 1:34` @ `100%` zoom, fitting cleanly inside a single `1366×768` or `1920×1080` viewport and printing 1-page Landscape `A4`/`Letter`).

### 1.1 LTR Layout (English, European, CJK, Indic)

```text
+----------------------------------------------------------------------------------+
| [LOGO] COMPANY OS  |  Page Title: Executive Overview    [Date] [User/Role] [RTL] | <- Top Header (Rows 1-2, H=54pt)
+------------------+---------------------------------------------------------------+
| SIDEBAR (A:C)    |  [ KPI Card 1 ]   [ KPI Card 2 ]   [ KPI Card 3 ]  [ KPI 4 ]  | <- KPI Hero Strip (Rows 4-7)
| 210 px fixed     |  $142,800 (+12%)  $38,400 (+8%)    1,284 Orders    3 Reorder  |
|                  +---------------------------------------------------------------+
| > Home (Active)  |                                                               |
|   Dashboard      |   PRIMARY WORKSPACE (Cols E:P, Rows 9-31)                     |
|   Data Entry     |   - Quick Launch Module Cards (on Home)                       |
|   Inventory      |   - Native Charts + Slicers (on Dashboard)                    |
|   Accounting     |   - Unlocked Input Form + Live Staging Row (on DataEntry)     |
|   Arabic RTL     |   - Conditional-Formatted Table (on Inventory / Accounting)   |
|   Transactions   |                                                               |
|                  +---------------------------------------------------------------+
| ---------------- |  Status: Saved | Mode: No-VBA / VBA | [Export PDF] [Refresh]  | <- Action Footer (Rows 33-34)
| [Exit App Shell] |                                                               |
+------------------+---------------------------------------------------------------+
```

### 1.2 Mirrored RTL Layout (Arabic, Persian, Urdu, Hebrew — `DisplayRightToLeft = True`)

Column `A` begins on the **right** edge automatically when `Worksheet.DisplayRightToLeft = True` (Excel mirrors columns `A → P` right-to-left seamlessly, **so your sidebar stays in columns `A:C` logically**, and Excel renders it on the **RIGHT**!).

```text
+----------------------------------------------------------------------------------+
| [LTR] [User/Role] [Date]   Page Title (AR): لوحة القيادة   | COMPANY OS [LOGO]  | <- Top Header (Mirrored)
+---------------------------------------------------------------+------------------+
|  [ KPI 4 ]   [ KPI Card 3 ]   [ KPI Card 2 ]   [ KPI Card 1 ] | SIDEBAR (A:C)    |
|  3 Alerts     1,284 Orders     $38,400          $142,800      | 210 px (RIGHT)   |
+---------------------------------------------------------------+                  |
|                                                               | < Home (Active)  |
|   PRIMARY WORKSPACE (Cols E:P, Rows 9-31)                     |   Dashboard      |
|   - Column flow R->L; text aligned Right; numerals Western    |   Data Entry     |
|   - Progress bars / arrows mirrored logically                 |   Inventory      |
|   - Charts: reverse category order only when chronological    |   Accounting     |
|     reading expects R->L; keep pie/donut ratios intact        |   Transactions   |
|                                                               | ---------------- |
+---------------------------------------------------------------+ [Exit App Shell] |
| [Refresh] [Export PDF] | Mode: No-VBA / VBA | Status: Ready   |                  |
+---------------------------------------------------------------+------------------+
```

> **Pro Mirroring Insight:** Because Excel's `DisplayRightToLeft = True` flips the grid itself (`A` moves right), **formulas referencing `A:C` for the sidebar and `E:P` for the workspace work identically in both LTR and RTL!** Only *free-floating shapes/charts* need horizontal mirroring when copying objects from an LTR sheet to an RTL sheet.

---

## 2. Workbook Architecture (4-Layer Tab Taxonomy)

Separate **Presentation**, **Input**, **Engine**, and **Storage** strictly so managers never break formulas and clerks never touch raw ledgers:

| Layer | Tabs | Default Visibility | Sheet Protection | Purpose |
| :--- | :--- | :---: | :---: | :--- |
| **L1 — Entry** | `Splash_Login` *(optional `.xlsm`)* | Visible on open only | Locked (inputs open) | Brand cover, role selector / login prompt, Macro-disabled fallback banner |
| **L2 — UI Shell** | `Home`, `Dashboard`, `Reports`, `ArabicRTL` | Visible by role | Locked (slicers/buttons allowed) | Executive cockpit, KPI cards, charts, navigation |
| **L3 — Operations** | `DataEntry`, `Inventory`, `Accounting`, `POS`, `HR` | Visible by role | Input cells **unlocked**, formulas locked | Controlled forms, `Ctrl+T` operational ledgers |
| **L4 — Engine & Data** | `Transactions`, `Calc_KPIs`, `Lists`, `Strings`, `Users`, `AuditLog`, `Archive` | `xlSheetHidden` (`.xlsx`) or **`xlSheetVeryHidden`** (`.xlsm`) | Locked (VBA unprotects transiently) | Raw normalized fact tables, lookup lists, localization strings, audit logs |

**Naming Convention:** Prefix tab names cleanly (`UI_` optional for internal teams; short human labels for executives). Keep internal Excel Table names prefixed `tbl` (`tblTransactions`, `tblInventory`, `tblCOA`, `tblUsers`, `tblAuditLog`, `tblStrings`) and named ranges prefixed `rng` (`rngRole`, `rngLang`, `rngTheme`).

---

## 3. Splash / Login & Role-Based Access Control (RBAC)

### 3.1 Three-Tier Access Model

| Role | Visible Tabs | Editable Areas | Allowed Actions |
| :--- | :--- | :--- | :--- |
| **Viewer / Exec** | `Home`, `Dashboard`, `Reports` | Slicers & date dropdowns only | View KPIs, filter, export PDF |
| **Clerk / Operator** | `Home`, `DataEntry`, `Inventory` *(view)* | Unlocked input cells on `DataEntry` | Submit validated records, search own entries |
| **Accountant** | `Home`, `Dashboard`, `Inventory`, `Accounting`, `Transactions` | Journal & reconciliation inputs | Post balanced journals, run bank rec, export PDF |
| **Admin** | **All** (including `Users`, `AuditLog`, `Calc_KPIs`, `Strings`) | Full workbook | Manage roles, toggle Ribbon/Kiosk mode, archive year-end |

### 3.2 Safe Login Flow (`.xlsm` Mode)
1. `Workbook_BeforeClose` saves state, switches to `Splash_Login` (if enabled), sets all operational/engine tabs to `xlSheetVeryHidden`, restores Excel chrome (`ExitKioskChrome`), and prevents leaving the user stranded with `0` visible tabs.
2. `Workbook_Open` launches `frmLogin` (flat UI, masked `PasswordChar = "*"`), checks `tblUsers` salted hash (`fnSimpleHash(salt & input)` — **never plaintext!**), logs timestamp + username + role into `AuditLog`, reveals only the tabs mapped to that role, enters optional Kiosk mode, and navigates to `Home`.
3. **If Macros Are Disabled:** `Splash_Login` already contains a clean non-macro fallback note ("Click *Enable Content* above to launch full app mode, OR click *Open No-VBA Mode* below") so the file degrades gracefully rather than showing a blank screen!

---

## 4. Navigation Sidebar Patterns (No-VBA vs. VBA Toggle)

Always support a **clean toggle** between zero-macro portability (`.xlsx`, Excel for Web, Mac/iPad) and rich desktop automation (`.xlsm`).

| Capability | Mode 1: **No-VBA Pure `.xlsx`** | Mode 2: **VBA `.xlsm` App Shell** |
| :--- | :--- | :--- |
| **Tab Switching** | Rounded shape buttons using `Ctrl+K` **Place in This Document** internal hyperlinks | Single shared parameterized macro `modCompanyUI.Nav_To("Dashboard")` |
| **Active Pill Highlight** | Pre-styled static pill on each sheet (duplicate sidebar cleanly per tab) | Dynamic highlight updates `Fill.ForeColor`, indicator bar & `rngActiveTab` |
| **Curved / Cutout Active Tab** | Overlapping white rounded-rect pill merging visually into workspace canvas | Same shape geometry + optional `Hide` inactive tabs so Tab Bar stays minimal |
| **Hide Excel Chrome** | Manual `View > Show` toggles (`Gridlines`, `Headings`, `Formula Bar` OFF) | `EnterKioskChrome` or workbook-scoped `customUI14.xml` (`startFromScratch="true"`) |
| **Role Security** | Sheet protection + view-only links | `xlSheetVeryHidden` + Login UserForm + `AuditLog` |
| **Records / CRUD** | Staging row + manual Paste Values (or `Office Script` / `Power Query`) | Instant `modCRUDAndSearch.bas` (`ListObject` + `Variant` array + live `ListBox` search) |
| **Compatibility** | **100%** Win, Mac, Web, iPad, Google Sheets | Desktop Windows (full) & Mac (subset); **no Web execution** |

### Sidebar Micro-UX Rules
- **Width:** `200–225 px` (`Columns A:C`, ~28–32 Excel char units combined), narrow `10–14 px` gutter (`Column D`) separating sidebar from workspace.
- **Row Height:** `30–34 pt` per menu item — generous touch/mouse hit area (`>= 40 px` equivalent).
- **Item Count:** `5–8` primary destinations max; group secondary tools (Print, Help, Toggle Chrome) below a subtle horizontal divider rule (`#334155`).
- **Active Indicator:** 3 px vertical accent pill (`#22C55E` or `#185C37`) on the **leading** edge (left edge in LTR, **right** edge in RTL) + `#1E293B` elevated pill fill + pure white bold text.

---

## 5. Dual Design-Token Palettes (Light Executive + Dark Navy Sidebar)

Follow the **60-30-10** balance rule and **WCAG AA (`>= 4.5:1`)** contrast across all body text and KPI callouts.

### Palette A — Daylight Executive (*Recommended Default*)

| Token Role | Hex | RGB (VBA / `openpyxl`) | Usage |
| :--- | :---: | :---: | :--- |
| **Canvas (60%)** | `#F8FAFC` | `248, 250, 252` | Sheet workspace background |
| **Card Surface** | `#FFFFFF` | `255, 255, 255` | KPI cards, chart containers, input panels |
| **Sidebar / Chrome (30%)** | `#0F172A` | `15, 23, 42` | Left (LTR) / Right (RTL) navigation rail |
| **Sidebar Active Pill** | `#1E293B` | `30, 41, 59` | Selected navigation button surface |
| **Sidebar Divider** | `#334155` | `51, 65, 85` | Hairline rules & muted footer labels |
| **Primary Brand Accent (10%)** | `#185C37` | `24, 92, 55` | Excel-authentic deep emerald (headers, primary buttons) |
| **Secondary Interactive** | `#0F766E` | `15, 118, 110` | Active links, secondary bars, teal focus |
| **Body Text Primary** | `#0F172A` | `15, 23, 42` | High-contrast titles & values (`17.4:1` on white) |
| **Body Text Muted** | `#475569` | `71, 85, 105` | KPI subtitles, captions, axis labels (`7.6:1` on white) |
| **Border Hairline** | `#E2E8F0` | `226, 232, 240` | `0.5 pt` thin card strokes (no thick black borders!) |
| **Editable Input Fill** | `#EFF6FF` | `239, 246, 255` | Unlocked operator input fields (`DataEntry`) |
| **Status: Positive / OK** | `#DCFCE7` / `#166534` | bg / text | `OK`, `BALANCED`, `>= Target` |
| **Status: Warning** | `#FEF3C7` / `#92400E` | bg / text | `LOW STOCK`, `PENDING` |
| **Status: Alert / Error** | `#FEE2E2` / `#991B1B` | bg / text | `REORDER`, `CHECK`, `OVERDUE` |

### Palette B — Executive Dark Cockpit (*Opt-In Only*)

Use only when explicitly requested for control-room / OLED displays: Canvas `#0B1120`, Card `#111827`, Sidebar `#020617`, Border `#1F2937`, Brand Accent `#22C55E`, Text `#F8FAFC`, Muted `#94A3B8`, Chart comparison `#475569`. **Never** slap neon cyan/magenta borders onto generic dark cards.

---

## 6. KPI Header Strip Anatomy & Dynamic Delta Formula

Each KPI Hero Card sits inside 2–3 merged columns × 4 rows (minimum safe width to prevent `###` overflow on billions!):

- **Row 1 (Label):** Uppercase/compact metric title (`9 pt`, muted `#475569`, e.g., `TOTAL REVENUE`).
- **Row 2 (Hero Value):** `18–22 pt` Bold `#0F172A`, formatted cleanly (`$#,##0,"K"` or `#,##0.00`).
- **Row 3 (Delta / Context):** Conditional-formatted pill using custom number format:
  ```text
  [Color10]"▲ "+0.0%;[Red]"▼ "-0.0%;#64748B "— "0.0%
  ```
- **Row 4 (Optional Micro-Bar):** Inline `REPT` bar or Sparkline / thin colored accent bottom rule (`3 pt` `#185C37`).

*Dynamic `Excel` Guard:* Always wrap KPI divisors in `IFERROR(DIVIDE_EXPR, 0)` or `IF(prev=0, 0, (curr-prev)/prev)` so empty filters never display `#DIV/0!`.

---

## 7. Print, PDF Export & One-Page Readiness

Every UI sheet in the Company Interface MUST ship print-ready:

| Setting | Value | Reason |
| :--- | :--- | :--- |
| **Paper Size** | **`A4`** (EMEA / AR / Global) or **`Letter`** (US/CA) | Match target country explicitly |
| **Orientation** | `Landscape` (dashboards/UI) · `Portrait` (invoices/receipts) | Preserves 3-zone app shell proportions |
| **Scaling** | `Fit Sheet on One Page` (UI dashboards) / `Fit All Columns on One Page` (multi-page ledgers) | Zero cut-off right columns |
| **Print Area** | Set strictly to workspace **excluding** off-sheet helper cells (optionally exclude Sidebar or keep for branded cover export!) | Crisp executive PDF output |
| **Print Titles** | Repeat header row on multi-page ledgers (`$1:$2`) | Readable printed tables |
| **Margins** | `Narrow` (`0.25"` L/R, `0.4"` T/B), `Center on page: Horizontally` | Maximizes legible card width |
| **Export Naming** | `<Company>_<Module>_YYYYMMDD_HHMM.pdf` via `modExportPDF.bas` | Timestamped audit-friendly archives |

---

## 8. 10-Point Pre-Delivery Company UI Craft Gate

Before shipping any Company Interface workbook:

1. **Zero Formula Errors:** `0` occurrences of `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, or `###` overflow across **all** tabs.
2. **Gridlines & Chrome Cleanliness:** `DisplayGridlines = False` on UI tabs; zero stray formatting outside `A:P`.
3. **100% Working Navigation:** Every sidebar hyperlink / button reaches an existing tab; zero dead-end buttons.
4. **Input vs. Formula Separation:** Operator input cells clearly tinted (`#EFF6FF`) & unlocked; formula cells protected.
5. **RTL Mirror Integrity:** Arabic/RTL sheets have `DisplayRightToLeft = True`, sidebar rendered on the right, right-aligned text, and intact BiDi tokens.
6. **Table & Validation Integrity:** Raw ledgers use official `Ctrl+T` Excel Tables; dropdowns pull dynamically from `Lists` sheet.
7. **Accounting Sanity:** Any ledger tab includes a live `ROUND(SUM(Debit)-SUM(Credit),2)=0` `"BALANCED"` check!
8. **Escape Hatch Verified:** Kiosk `.xlsm` builds include an Admin Restore button + `Workbook_BeforeClose` chrome reset + non-macro fallback note.
9. **PDF Visual Check:** Export every key tab via Excel COM -> PDF -> PNG and inspect visually for truncation, overlaps, chart label collisions, and `>= 4.5:1` contrast.
10. **Zero Hardcoded Secrets / Paths:** Portable relative paths (`ThisWorkbook.Path` with OneDrive guard) and no plaintext credentials.
