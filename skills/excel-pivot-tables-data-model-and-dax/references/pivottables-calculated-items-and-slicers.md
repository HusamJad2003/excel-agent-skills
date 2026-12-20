# PivotTables, Calculated Items, Slicer Camouflage & Report Connections

Complete operational runbook for building rock-solid PivotTables, `Calculated Fields`/`Items`, clean `PivotCharts`, `Timelines`, and borderless camouflaged Slicers — preserving 100% of prior craft.

---

## 1. PivotTable Setup & Mandatory Post-Create Configuration

**Sources:** `IDEA-0346` (NB1); `IDEA-0132` (Excel Online); `IDEA-0160` (دروس hr أونلاين); *Excel Campus*; *Data Tutorials*; *Josh Aharonoff* (`IDEA-0091`).

### 1.1 Create Cleanly
1. Ensure data is an official **Excel Table** (`Ctrl + T`, clean Row 1 headers, zero blanks) OR comes straight from Power Query **`Close & Load To... > PivotTable Report`** / **`Data Model`**.
2. Insert onto a dedicated **`KPIs`** or **`Calculations`** sheet *(never directly onto the presentation `Dashboard` sheet!)*:
   - Ribbon: `Insert > PivotTable > From Table/Range`
   - Shortcuts: **`Alt + N + V`** | **`Alt + N + V + T`** | **`Alt + N + V, D`** *(PivotTable to Data Model)*
3. Drag fields into **`Rows`**, **`Columns`**, **`Values`**, and **`Filters`**:
   - **Auto-Count vs Sum (Excel Campus):** Dropping a **text ID** (e.g., `Rental ID`) into `Values` defaults to **`Count`**; dropping a numeric column (`Revenue`) defaults to **`Sum`**.
   - **Collapse Row Hierarchies:** `Right-click row label > Expand/Collapse > Collapse Entire Field` (`IDEA-0091`).
   - **Repeat Row Labels / Tabular Layout:** `Design > Report Layout > Show in Tabular Form` + `Repeat All Item Labels` when exporting clean flat tables!
   - **Date Grouping:** Right-click a date field -> **`Group...`** -> select `Years`, `Quarters`, `Months` *(fails if **even one** text/blank cell sits in the date column!)*.

### 1.2 Mandatory Settings Immediately After Inserting
| Setting | Exact Path | Why Mandatory |
| :--- | :--- | :--- |
| **Disable `Generate GetPivotData`** | `PivotTable Analyze > PivotTable (Options dropdown) > uncheck Generate GetPivotData` | Leaving it ON locks every dragged cell formula to the **same single cell**! |
| **Disable `Autofit column widths on update`** | Right-click Pivot -> `PivotTable Options > Layout & Format > uncheck Autofit column widths on update` | Prevents slicers from resizing columns and destroying dashboard alignments! |
| **Preserve cell formatting** | Same dialog -> ✅ **`Preserve cell formatting on update`** | Keeps custom colors/currency/alignment after `Refresh` |
| **Show empty values cleanly** | Same dialog -> **`For empty cells show:`** `0` (optional) | Avoids blank holes in KPI formulas & charts |
| **Hide PivotChart Field Buttons** | `PivotChart Analyze > Field Buttons > Hide All` | Eliminates ugly gray dropdown clutter on executive & HR reports (`IDEA-0160`) |
| **Disable Auto-Sort surprises** | Sort explicitly via `More Sort Options > Descending by Sum of Revenue` | Keeps Top-N rankings stable across refreshes |

> **Formatting Helper Add-In (from source):** **`Pivot Pal`** add-in accelerates bulk PivotTable formatting (Data Tutorials / Excel Campus context).

---

## 2. `Calculated Fields` vs `Calculated Items` (and `Show Values As`)

### 2.1 `Calculated Field` (New Column Formula on Aggregated Totals)
`PivotTable Analyze > Fields, Items, & Sets > Calculated Field...`
- **Classic Margin Example:** `= (Revenue - Cost) / Revenue` *(Excel evaluates `SUM(Revenue) - SUM(Cost)` divided by `SUM(Revenue)` — **correct** weighted ratio, NOT average of row margins!)*
- **Critical Trap:** **NEVER** multiply `Qty * UnitPrice` inside a Calculated Field — Excel computes `SUM(Qty) * SUM(UnitPrice)` (huge wrong number!). Compute row-level `Qty * UnitPrice` inside the Table/Power Query, or use a **DAX `SUMX` measure**!
- *(Unavailable inside Data Model PivotTables — write **DAX Measures** instead!)*

### 2.2 `Calculated Item` (Grouping Text Categories Inside a Field — `IDEA-0346`)
`PivotTable Analyze > Fields, Items, & Sets > Calculated Item...`
1. Click inside an item label cell of the target field (e.g., `Vehicle Type`).
2. Create grouped formulas:
   - `Cars_Combined` = `=Car + Taxi`
   - `Transit_Combined` = `=Bus + Minibus`
   - `Light` = `=Van + Bike` (or `Motorcycle`)
3. **MANDATORY:** Filter out / **hide the raw ungrouped items** (`Car`, `Taxi`, `Bus`, `Minibus`) from the row filter dropdown so totals are **not double-counted**!
- **Note:** Better alternative for large/Data-Model builds: build a mapping column (`Group`) inside Power Query (`excel-power-query-etl-and-m-code`) so zero double-counting risk exists!

### 2.3 High-Value `Show Values As` (Right-Click Value Cell)
- `% of Grand Total` · `% of Column Total` · `% of Parent Row Total`
- `Difference From` / `% Difference From` (select `Base field = Month`, `Base item = (previous)` for instant MoM!)
- `Running Total In` (cumulative YTD!)
- `Rank Largest to Smallest`

---

## 3. Slicers, Timelines & `Report Connections`

1. Click inside a PivotTable -> **`Insert > Slicer`** (`Region`, `Category`, `Product`, `Day`, `Urban/Rural`) and/or **`Insert > Timeline`** *(requires a true Excel Date column!)*.
2. **Multi-Pivot Sync:** Right-click Slicer/Timeline -> **`Report Connections...`** -> check **every** PivotTable/PivotChart that should filter together!
   - *(Power Pivot note: Both PivotTables must share the **same Data Model** connection or Pivot Cache to appear in `Report Connections`!)*
3. **CRITICAL Exclusion Rule (NB1 EN summary):** Intentionally **EXCLUDE time-series trend sheets** (e.g., **`Monthly Trend`**) from **year/month Slicers** so multi-year curves remain intact when executives slice a single month!
4. **Fast Reset:** Right-click Slicer -> **`Clear Filter`** (or click funnel-X icon in top-right; shortcut inside slicer: **`Alt + C`**).
5. **Hide Unused Slicer Items:** Right-click Slicer -> `Slicer Settings` -> check **`Hide items with no data`**.

---

## 4. Four Tips to Camouflage Pivot Slicers (`IDEA-0417` — TeachExcel)

Transforms blocky default Excel slicers into sleek, native web-app filter chips!

1. **Hide Header:** Right-click Slicer -> **`Slicer Settings...`** -> uncheck **`Display Header`**.
2. **Snap & Horizontal Multi-Column Layout:** Under **`Slicer`** ribbon tab -> enable **`Align > Snap to Grid`** (or `Snap to Shape`), resize width to match header/card strip, and set **`Buttons > Columns`** equal to item count (e.g., `4` or `5`) for a clean horizontal pill bar!
3. **Remove Outer Border & Fill (Custom Style):**
   - Select the Slicer -> **`Slicer` tab > Styles gallery** -> right-click closest base style -> **`Duplicate...`**.
   - Name it `Camo_Light` (or `Camo_Dark`).
   - Select **`Whole Slicer`** -> **`Format...`** -> **`Border > None`** AND **`Fill > No Color`**.
   - Style **`Selected Item with Data`** (e.g., brand accent `#185C37` fill + white bold text) and **`Unselected Item with Data`** (subtle `#F1F5F9` pill or transparent).
   - Click **`OK`** -> **MANDATORY:** *explicitly click your newly created **`Camo_Light`** thumbnail in the Slicer Styles gallery* — creating a duplicate style does **NOT** apply it automatically!
4. **Lock Pivot Column Widths:** Right-click PivotTable -> **`PivotTable Options > Layout & Format`** -> uncheck **`Autofit column widths on update`**.

---

## 5. PivotTable Quick Troubleshooting

| Issue | Fix |
| :--- | :--- |
| New rows missing after `Refresh` | Source was static range instead of `Ctrl+T` Table — convert to Table and update `PivotTable Analyze > Change Data Source` |
| Same number repeated when dragging KPI formula | `Generate GetPivotData` was left ON — uncheck it (Section 1.2) |
| Date field won't group by Month/Year | At least one blank or text string exists inside the Date column — clean via Power Query or `Text to Columns > DMY` |
| Slicer doesn't show second PivotTable in `Report Connections` | Second Pivot created from a separate cache — copy/paste the first PivotTable and rebuild fields, OR load both into the **Data Model** |
| Values show `Count` instead of `Sum` | Blank or text cell inside numeric column — rescue text numbers first, then `Value Field Settings > Sum` |
| Arabic RTL layout reversed | Enable `Page Layout > Sheet Right-to-Left` (mirror Slicer panel to the **right**!) |

---

## 7. Real-World Video-Mined Advanced Pivot Playbooks (`v1.5`)

*Distilled from Leila Gharani's [`yHzT_BUggQk`](https://www.youtube.com/watch?v=yHzT_BUggQk) (`2.37M` views, 13 chapters), [`Yv7QBZXEDDc`](https://www.youtube.com/watch?v=Yv7QBZXEDDc) (`2.00M` views, 12 chapters), and [`Q3YY1Ue9j-k`](https://www.youtube.com/watch?v=Q3YY1Ue9j-k) (`488K` views, 9 chapters).*

### 7.1 `Show Report Filter Pages` (1-Click Per-Branch / Per-Rep Reports)
1. Place **`Branch`** or **`SalesRep`** in the PivotTable **Filters** area.
2. Go to **`PivotTable Analyze > Options (dropdown) > Show Report Filter Pages...`**.
3. Excel clones a separate formatted worksheet per unique item (`Cairo`, `Riyadh`, `Dubai`, ...) in 1 second!
4. **Pro guard:** Always disable **`PivotTable Options > Layout & Format > Autofit column widths on update`** *before* cloning — otherwise every refresh destroys carefully tuned layouts!

### 7.2 Multi-Sheet Pivot Decision Tree (Never Flatten with `VLOOKUP`!)
| Scenario | Winning Architecture | Why |
| :--- | :--- | :--- |
| Same columns across sheets (`Jan`, `Feb`, `Mar` or `Store_A`, `Store_B`) | **Power Query `Append`** → single Pivot (`Store` tag column added!) | Zero manual copy-paste; new tabs fold in automatically |
| Different tables with shared keys (`FactSales` + `DimProduct` + `DimStore`) | **Data Model Relationships (Star Schema)** → Power Pivot | Avoids massive `VLOOKUP`/`XLOOKUP` duplication & keeps workbook small |

### 7.3 Disconnected Slicer KPI Switcher (`DAX` Dynamic Metric!)
Let executives pick **`Revenue` / `Orders` / `Unique Customers`** from a single Slicer pill:
1. Create a tiny 1-column Table `tbl_Metrics` (`Metric`: `Revenue`, `Orders`, `Unique Customers`) → add to **Data Model** (*do NOT link relationships!*).
2. Add base measures + switcher measure:
   ```dax
   Total Revenue    := SUM(FactSales[Amount])
   Total Orders     := COUNTROWS(FactSales)
   Unique Customers := DISTINCTCOUNT(FactSales[CustomerID])

   Selected KPI :=
   SWITCH(
     SELECTEDVALUE(tbl_Metrics[Metric], "Revenue"),
     "Revenue",          [Total Revenue],
     "Orders",           [Total Orders],
     "Unique Customers", [Unique Customers],
     BLANK()
   )
   ```
3. Format dynamically inside `Selected KPI` (or a sibling `KPI Format` measure via `FORMAT(...)` for display cards — keep numeric measure separate for charts!).
4. *(Legacy Excel 2016 compatibility where `SELECTEDVALUE` is unavailable: `IF(HASONEVALUE(tbl_Metrics[Metric]), VALUES(tbl_Metrics[Metric]), "Revenue")`.)*
