# Workbook Layer Architecture & Formatting Craft Playbook

Complete preservation and expansion of prior `excel-formulas-cleaning-and-tables` design rules — 4-tab layer separation, Tiger Spreadsheet Solutions 14 formatting tips, financial modeling color coding, `Ctrl+T` hygiene, and Mobile/iPad polish.

---

## 1. The 4-Layer Workbook Architecture (`Data` / `Calc` / `UI` / `Archive`)

**Source:** *Do's & Don'ts of Excel Spreadsheet Design (with Examples)* (Leila Gharani — `323,570` views, https://www.youtube.com/watch?v=7LjXpCcibks).

| Layer | Tab Examples | Rules |
| :--- | :--- | :--- |
| **1. `UI` / Presentation** | `Home`, `Dashboard`, `DataEntry`, `Reports` | Zero raw dumps, gridlines OFF, clean whitespace, frozen shell grid, print/PDF-ready. |
| **2. `Calc` / Model** | `Calc_KPIs`, `Calc_Charts`, `TrialBalance` | Staging formulas, `SUMIFS`/`XLOOKUP`, chart helper series, reconciliation checks. Zero hardcoded mystery numbers! |
| **3. `Data` / Tables** | `Transactions`, `Customers`, `Products`, `Inventory` | Official **`Ctrl+T`** Excel Tables, Row 1 headers ONLY, zero merged cells, zero blank rows above Row 1, zero subtotal rows mixed inside records! |
| **4. `Control` & `Archive`** | `Control` (or `sys_Config`), `Archive_2025` | Version changelog, last refresh timestamps, assumptions box, `tbl_i18n`, audit error log, closed-year snapshots. |

**Financial Modeling Font Color Convention (Universal Wall Street / Big-4 Standard):**
- **Blue font (`#0000FF`)** *(or soft blue tint `#EFF6FF` on Data Entry forms)*: **Hardcoded User Inputs**
- **Black / Slate font (`#0F172A`)**: **Same-sheet Formulas**
- **Green font (`#15803D`)**: **Cross-sheet Links** (`='Transactions'!E2`)
- **Red font (`#DC2626`)**: **External workbook links / Errors / Unbalanced alerts** *(use sparingly!)*

---

## 2. 14 Formatting Tips — Cramped Sheet to Presentation Quality

**Source:** *14 Excel Formatting Tips (Make Excel BEAUTIFUL!)* (Tiger Spreadsheet Solutions — `IDEA-0004`, Beginner).

1. Insert **buffer columns** (`Ctrl + Spacebar` → `Ctrl + Shift + +`) and set width to **`3`** (`Home > Format > Column Width`). Insert **buffer rows** (`Shift + Spacebar` → `Ctrl + Shift + +`) for breathing space.
2. Set data column widths to **multiples of `5` or `7`** (e.g., `10`, `15`, `20` or `14`, `21`) and press **`F4`** to repeat across adjacent columns instantly.
3. Select the entire data block (`Ctrl + Shift + Right`, then `Ctrl + Shift + Down`) and switch to one clean sans-serif family (`Arial` or `Segoe UI`).
4. Standardize headers to uppercase (`=UPPER(cell)` → `Ctrl + R` → **Paste Values** `Ctrl + Shift + V`), size **`9 pt`** bold.
5. Transfer styles cleanly using **Paste Formats** (`Ctrl + C` → `Ctrl + V, T`).
6. Merge **only the outer sheet banner title** (`Alt + H, M`) — **never inside `Data` tables!**
7. Apply a subtle **vertical gradient fill** (`Ctrl + 1 > Fill > Fill Effects`) or flat corporate solid brand fill on title headers.
8. Apply **light/dark gray horizontal top, middle, and bottom borders ONLY** (`Ctrl + 1 > Border`) — **ZERO vertical cage bars and NEVER `All Borders` (`Alt + H, B, A`)!**
9. Freeze header row/column (`Alt + W, F, F`).
10. Hide non-essential helper columns (`Alt + H, O, U, C`) — prefer moving them to `Calc_*`!
11. Apply **one base header color** (e.g., Excel Green `#185C37` or Navy `#0F172A` with bold white text).
12. Add **Headers & Footers** (`Page Numbers`, `File Path`, `Date`) for distributed printouts.
13. Left-align text, **right-align numbers**, center-align short status pills/codes/dates (`ISO` `YYYY-MM-DD`).
14. Turn **Gridlines OFF** (`Alt + W, V, G`) on presentation tabs; keep faint zebra striping (`#F8FAFC`) on wide ledgers for horizontal eye tracking!

---

## 3. Official Excel Tables (`Ctrl + T`) Hygiene Checklist

Before pressing **`Ctrl + T`** (`Insert > Tables > Table`):
- [ ] **Row 1** has unique, descriptive, single-row column headers (no blanks, no duplicates).
- [ ] **Zero merged cells** anywhere in the range.
- [ ] **Zero blank rows** between headers and data, or completely blank separator rows inside data.
- [ ] **Zero `Total` rows mixed inside data** — enable **`Table Design > Total Row`** instead (uses `SUBTOTAL`, ignores filtered-out rows!).
- [ ] Rename the table immediately in **`Table Design > Table Name`** using clean ASCII `tbl_` prefix (`tbl_Sales`, `tbl_Inventory`, `tbl_Journal`).
- [ ] Disable unnecessary banded columns; keep crisp **Banded Rows** + subtle header fill matching your 12-slot Theme.
- [ ] Format **14+ digit IDs, National IDs, Barcodes, IBANs, Phone numbers** as **`Text` (`@`) BEFORE typing or pasting** to stop `1.23E+13` corruption!

---

## 4. Split-Screen Distant Column Comparison

**Source:** *تقسيم شاشة ورقة الإكسيل لمقارنة البيانات الموجودة فيها والتعديل عليها.* (المجلة الثقافية — NB4 playbook).

Compare distant columns (e.g., `2016` vs `2026` budgets) side by side while writing live variance formulas:
1. Select the top-left data cell below column headers and right of row IDs.
2. Run **`View > Window > Freeze Panes`**.
3. Run **`View > Window > Split`** to create movable panes.
4. Scroll each pane independently so distant columns sit side by side, inspect, and write `=Current - Prior`.
5. Double-click the split bar to remove when finished.

---

## 5. Mobile Excel & iPad Polish Rules (Preserved Craft)

**Sources:** *شرح برنامج الاكسل على الموبايل* (نبذة ابداعية — `IDEA-0148`); *تجربة اكسل على الايباد* (عماد أبل — `IDEA-0139`).

- **Excel Mobile (iOS/Android):**
  - Select ID columns → **`Home > Number Format > Text`** *before* typing 14+ digit IDs (stops `E+` scientific notation!).
  - Tap sheet tab → **`Color`** (semantic layer color!) or **`Duplicate`** (`Sheet1 (2)`) *before* testing risky formula changes.
  - Keep KPI cards stacked vertically (`1–2` cols wide) so managers avoid pinch-zooming.
- **Excel on iPad:**
  - Insert clean rounded KPI callout shapes (`Total 27`), fill with brand accent, **align text `Center` + `Middle`**.
  - Use **`Draw` tab** with Apple Pencil for live executive review markup — never leave shape text unaligned on tablet screens.

---

## 6. Anti-AI-Slop Formatting Audit Checklist

- [ ] No default rainbow fills (`yellow` + `neon green` + `cyan` headers).
- [ ] No `All Borders` heavy black grid boxes on reports.
- [ ] No `Comic Sans`, mixed 4-font soup, or tiny `< 8 pt` labels.
- [ ] No `###`, clipped Arabic descenders, or scientific `E+` IDs.
- [ ] Whitespace padding (`buffer col width = 3`, generous `row height`) between cards and panels.
- [ ] Every formula cell visually separated from hardcoded operator inputs.
- [ ] Headers/Footers configured before calling the workbook "final".

---

## 7. FAST & ICAEW Tab-Layer Taxonomy (Standardize Every Corporate Workbook, `v1.6`)

Separate every file into **predictable, color-coded layers** so any accountant, auditor, or CFO understands the entire workbook in 10 seconds (*ICAEW Principles P7, P9, P10, P13, P14*):

| Layer Order | Example Tabs | Tab Color (Hex) | User Edit Permission |
| :-: | :--- | :--- | :--- |
| **1. Cover & Nav** | `Home`, `About`, `TOC`, `User_Guide` | Deep Slate `#0F172A` | Locked (Buttons/Links only) |
| **2. Control & Checks** | `Checks`, `GL_Check`, `Alerts`, `Dashboard` | Emerald `#0F766E` / Crimson `#B91C1C` (if err) | Locked (`BALANCED = 0.00` hub!) |
| **3. Inputs & Master** | `Inputs`, `Assumptions`, `Config`, `Products`, `Customers` | Royal Blue `#1D4ED8` | **Unlocked blue `#EFF6FF` cells ONLY** |
| **4. Operational Logs** | `Sales_Log`, `Purchases_Log`, `Cash_Moves`, `Staging` | Teal `#0D9488` | Structured `Ctrl+T` Tables (append-only!) |
| **5. Calculations / Engine** | `KPIs_Calc`, `Schedules`, `PQ_Outputs`, `Prep` | Cool Gray `#64748B` | Strictly Locked (zero manual edits!) |
| **6. Print / Export Outputs** | `Report_A4`, `Handover_A4`, `Receipt_80mm`, `Invoices` | Amber `#B45309` | Locked (`Print_Area` verified `>=70%`!) |
| **7. System / Audit Log** | `sys_AuditLog`, `sys_AlertLog`, `tbl_i18n` | Dark Gray `#334155` | `xlSheetVeryHidden` UX gate *(remember: not DRM!)* |
