# Dashboard Architecture, Blueprints, Zero-VBA Navigation Sidebars & Split-Screen

Complete executive Excel dashboard layering, 5 preserved real-world dashboard blueprints, 4 zero-VBA navigation sidebar recipes (including the cross-app PowerPoint `Fragment` curved active-tab menu), and Split-Screen comparison.

---

## 1. Four-Layer Dashboard Workbook Architecture

Every executive Excel dashboard separates data, calculations, presentation, and audit metadata into distinct tabs:

| Tab Layer | Purpose | Rules |
| :--- | :--- | :--- |
| **`Data`** (or `Transactions`) | Clean raw `Ctrl+T` Excel Tables or Power Query outputs | Zero formatting fluff, zero merged cells, Row 1 headers |
| **`KPIs`** (or `Calculations`) | Hidden/utility sheet holding PivotTables, staging ranges, `SUMIFS`/`GROUPBY`, chart helper tables | Disable `Generate GetPivotData` & `Autofit column widths`; blue font on formulas |
| **`Dashboard`** (front-end) | Executive canvas: KPI Hero Cards, linked charts, camouflaged Slicers, nav sidebar | **`View > Gridlines` OFF** (`Alt+W+V+G`), `Headings` OFF optional, locked print area |
| **`Control`** (or `Admin`) | Data dictionary, refresh timestamps, changelog, version, author | Mandatory for shared enterprise workbooks |

*(Pair with `excel-company-interface-app-shell` when building a full multi-module Splash/Login/Kiosk Company Interface!)*

---

## 2. Five Preserved End-to-End Dashboard Blueprints

### 2.1 Regional Interactive Dashboard (*Deepak EduWorld* — `IDEA-0070`)
1. Insert two PivotTables onto separate analysis tabs (`Insert > PivotTable > From Table/Range`).
2. Build one polished chart; **copy/paste (`Ctrl+C`, `Ctrl+V`)** for each region (`North`, `South`, `East`, `West`), right-click -> **`Select Data > Edit`** to retarget series ranges *(guarantees identical pixel widths, fonts, and spacing!)*.
3. Style KPI card shapes: **`No Outline`**, uniform brand fill, consistent **`60%` transparency** across **every** card (never mix opacity levels!).
4. Single header base color (e.g., dark green + bold white text); hide helper columns with **`Alt + H + O + U + C`**.

### 2.2 Small Business Inventory, Sales & Profit Dashboard (*Tech Table Tutor* — `IDEA-0416`)
1. Maintain structured **`Inventory`** and **`Sales`** Excel Tables; look up purchase cost (`=XLOOKUP` or legacy `=VLOOKUP(A2, InventoryTable, 4, FALSE)`).
2. Calculate `Total Cost = Qty Sold * Purchase Price` and `Profit = Revenue - Cost`.
3. `Dashboard` tab: PivotCharts (Column/Pie) by `Product ID` & `Qty Sold`, bold Summary Cards (`=SUM(SalesTable[TotalAmount])`, `=SUM(ProfitSheet[Profit])`), plus **Date** & **Product** Slicers.

### 2.3 Cafe Orders / Excel Campus Interactive Pivot Dashboard (`IDEA-0370`)
1. Official `Ctrl+T` Table -> PivotTables on `KPIs` tab -> `Revenue by Team Member`, `Monthly Peak Sales`.
2. PivotCharts (`Alt+F1` / `PivotTable Analyze > PivotChart`) -> **`Field Buttons > Hide All`**; for percent-of-total bars lock **`Axis Options > Maximum = 1.0`**.
3. Place charts on `Dashboard`, add Slicers (`Day`, `Month`, `Category`) wired via **`Report Connections`** (exclude `Monthly Trend` from year slicers!).

### 2.4 HR Executive Report Dashboard (*دروس hr أونلاين* — `IDEA-0160`)
- Summarize years of experience, nationalities, headcount, and departments via PivotTables -> PivotCharts -> **MANDATORY `PivotChart Analyze > Field Buttons > Hide All`** and delete unused `Total` labels before presenting!

### 2.5 Maintenance Tracker / CMMS Dashboard (*Excel For Freelancers* — `IDEA-0047`)
- PivotTables from `WorkOrders` table (`Status`, `Job Priority` e.g. in `K5:K8`) + Slicers + dashboard shapes linked to Pivot cells (`=KPIs!K6`). *(If adding VBA menu buttons, use ONE shared parameterized macro — see `excel-vba-core-and-error-handling`!)*

---

## 3. Four Zero-VBA Workbook Navigation Sidebars

> **Golden Rule:** Never write VBA macros purely to jump from sheet to sheet when native `Ctrl + K` hyperlinks work instantaneously with zero security warnings across Windows, Mac, Web, and Mobile!

### Option 1 — Built-In Navigation Pane
- **`View > Navigation`**. Instant tree of sheets/tables/charts. *(Known limitation: **resets/closes when Excel reopens**.)*

### Option 2 — Dedicated Table of Contents (TOC) Sheet
- Minimalist index sheet with cards/rows linked via **`Ctrl + K` > `Place in This Document`** + small **`← Home`** link in cell `A1` of every tab.

### Option 3 — Persistent Dark-Blue App-Style Sidebar (*Kenji Explains* — `IDEA-0346`)
1. Hide gridlines (`Alt + W + V + G`).
2. Fill left sidebar columns (e.g., `A:B`, width `3` padding + `20` labels) in **dark navy/blue** (`#0F172A` or `#1E3A8A`).
3. Style the **active tab row** with **white fill (`#FFFFFF`)**, **dark bold text**, and clean border (looks like an active web nav tab!).
4. Select each sidebar item -> **`Ctrl + K` > `Place in This Document`** -> target worksheet.
5. **Copy-paste** the complete sidebar across all tabs — change **only which row gets the white "active" highlight** on each sheet!

### Option 4 — Curved Active-Tab Side Menu (Cross-App PowerPoint `Fragment` — `IDEA-0216`, *Other Level's*)
Solves Excel's lack of native `Merge Shapes` cleanly **without VBA**:
1. In **Excel**: hide gridlines & headings; insert a rounded-rectangle sidebar (e.g., brand purple/navy) and tint canvas cells subtly.
2. Insert a **Round Same Side Corner Rectangle**, rotate **`270°`**, **`Align Right`**, drag its yellow corner handle into a smooth half-circle tab.
3. Paste into **PowerPoint**, overlay a rectangle, select both -> **`Shape Format > Merge Shapes > Fragment`** to carve the concave curved active-tab cutout!
4. Copy the carved cutout back to **Excel**, fill **`White`** (matching canvas!) seamlessly against the active item.
5. Add subtle icons + text boxes over the sidebar and wire **`Ctrl + K` Hyperlink** on **each text box** to its worksheet. *(Add gradient transparency bottom-fade if layering over a subtle cover photo.)*

---

## 4. Split-Screen Side-by-Side Comparison

**Source:** *تقسيم شاشة ورقة الإكسيل* (المجلة الثقافية).
1. Click top-left data cell below column headers and beside row IDs.
2. **`View > Window > Freeze Panes`** -> **`View > Window > Split`**.
3. Drag divider bars to bring distant columns (e.g., `2018` vs `2026` totals) directly side by side for visual audits or live variance formulas.
4. Click `View > Split` again to exit; use **`View > New Window` + `View > Arrange All > Vertical`** when comparing **two different sheets** of the same workbook live!

---

## 5. Preserved Source Audit (`NO_TECHNICAL_STEPS`)
- `IDEA-0132` (*الجداول المحوريه*, Excel Online): `[NO_TECHNICAL_STEPS]` intro only — clean tabular dataset -> PivotTable instead of manual formulas.
- Catalog-only entries without expanded step recipes: *Ahmed Talaat 6-min Pivot*, *MyExcelOnline Full Course*, *Computer Tech Academy Dashboards*, *Simple Sheets CMMS*, *WPDev Google Sheets Dashboard* (see `excel-google-sheets-and-apps-script`).
