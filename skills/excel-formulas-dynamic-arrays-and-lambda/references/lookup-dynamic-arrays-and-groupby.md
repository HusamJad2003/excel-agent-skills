# Lookups, Conditional Math, Dynamic Arrays, GROUPBY & Spill Debugging

Complete Excel 365 formula reference for modern lookup, aggregation, dynamic-array reshaping, pivot-free `GROUPBY`/`PIVOTBY`, error diagnostics, and international locale compatibility.

---

## 1. Modern Lookup Functions

### 1.1 `XLOOKUP` (Default Replacement for `VLOOKUP`, `HLOOKUP`, `INDEX/MATCH`)
Syntax:
```excel
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
```
- **Exact match with clean fallback (default `match_mode = 0`):**
  ```excel
  =XLOOKUP([@SKU], tblProducts[SKU], tblProducts[UnitPrice], "Missing SKU")
  ```
- **Left lookup (impossible in `VLOOKUP`):**
  ```excel
  =XLOOKUP(E2, tblEmp[Email], tblEmp[EmpID], "Not Found")
  ```
- **Two-way / 2D lookup (nested `XLOOKUP`):**
  ```excel
  =XLOOKUP([@Product], tblPrices[Product], XLOOKUP([@Region], tblPrices[#Headers], tblPrices))
  ```
- **Multi-criteria lookup (concatenation or boolean product):**
  ```excel
  =XLOOKUP(1, (tblRates[SKU]=[@SKU])*(tblRates[Currency]=[@Currency]), tblRates[Rate], 0)
  ```
- **Multi-column spill return (returns Name + Dept + Title horizontally):**
  ```excel
  =XLOOKUP(A2, tblEmp[ID], tblEmp[[Name]:[Title]], "")
  ```
- **Last occurrence (`search_mode = -1`, ideal for latest price/status):**
  ```excel
  =XLOOKUP([@SKU], tblPriceLog[SKU], tblPriceLog[NewPrice], , 0, -1)
  ```
- **Approximate bracket lookup (`match_mode = -1` exact or next smaller, no sorting required):**
  ```excel
  =XLOOKUP([@Revenue], tblTiers[MinRev], tblTiers[CommissionPct], 0, -1)
  ```
- **Wildcard lookup (`match_mode = 2`):**
  ```excel
  =XLOOKUP("*" & F2 & "*", tblProducts[Description], tblProducts[SKU], "No Match", 2)
  ```

### 1.2 `INDEX / MATCH` (Compatibility Fallback for Excel 2016/2019 & Legacy Workbooks)
```excel
=IFNA(INDEX(tblProducts[UnitPrice], MATCH([@SKU], tblProducts[SKU], 0)), "Missing SKU")
```
- **2D `INDEX / MATCH / MATCH`:**
  ```excel
  =INDEX(tblMatrix, MATCH([@Product], tblMatrix[Product], 0), MATCH([@Region], tblMatrix[#Headers], 0))
  ```
- **Legacy `VLOOKUP` pattern (preserved from Tech Table Tutor `IDEA-0416` Small Business template):**
  ```excel
  =VLOOKUP(A2, InventoryTable, 4, FALSE)
  ```
  Always pass `FALSE` (or `0`) for exact match in financial/inventory lookups; prefer `XLOOKUP` or `INDEX/MATCH` in new Excel 365 builds so inserting columns never breaks column index `4`.

### 1.3 `DGET` — Unique Multi-Criteria Database Lookup
**Source:** *شرح البحث الاحترافي في الاكسل بمعادلة البحث dget* (Excel Online — `IDEA-0147`, note: source flagged `[NO_TECHNICAL_STEPS]` with formula summary preserved).
1. Create a criteria block whose headers match the **exact** database column headers.
2. Put criteria values on the row(s) directly below (same row = `AND`, separate rows = `OR`).
3. Formula:
   ```excel
   =DGET(tblStaff[#All], "Salary", H1:I2)
   ```
- **Guard:** `DGET` returns **`#NUM!`** if **more than 1 row** matches, and **`#VALUE!`** if **0 rows** match. Wrap safely or use `FILTER`/`XLOOKUP` when duplicates are possible.

---

## 2. Conditional Aggregation & `SUMPRODUCT`

| Function | Production Formula Pattern | Notes |
| :--- | :--- | :--- |
| `SUMIFS` | `=SUMIFS(tblSales[Amount], tblSales[Region], "Riyadh", tblSales[Date], ">="&EOMONTH(G2,-1)+1, tblSales[Date], "<="&EOMONTH(G2,0))` | Sum-range comes **first** (opposite of `SUMIF`) |
| `COUNTIFS` | `=COUNTIFS(tblTasks[Status], B2, tblTasks[Priority], "High")` | Fast multi-criteria count; avoids volatile helpers |
| `AVERAGEIFS` | `=IFERROR(AVERAGEIFS(tblSales[Margin], tblSales[Rep], A2), 0)` | Throws `#DIV/0!` when zero rows match |
| `MAXIFS` / `MINIFS` | `=MAXIFS(tblOrders[OrderDate], tblOrders[CustomerID], A2)` | Excel 2019+/365; replaces CSE array `MAX(IF(...))` |
| `SUMPRODUCT` | `=SUMPRODUCT(tblSales[Qty], tblSales[Price], 1 - tblSales[Discount])` | Weighted revenue without helper column |
| Weighted Average | `=SUMPRODUCT(tblBond[Rate], tblBond[Balance]) / SUM(tblBond[Balance])` | Safe when all balances > 0 |
| `SUMPRODUCT` with criteria | `=SUMPRODUCT((tblSales[Region]=G2)*(tblSales[Status]<>"Cancelled")*tblSales[Amount])` | Multiply booleans `(cond1)*(cond2)` — **never** use entire `A:A` columns |
| `COUNTIF` (legacy tracker) | `=COUNTIF(StatusCol, B2)` | Format summary cells in **blue font** (`IDEA-0061`) |
| `SUBTOTAL` (visible rows) | `=SUBTOTAL(109, tblSales[Amount])` | `109` = `SUM` ignoring AutoFilter & manually hidden rows |
| `AGGREGATE` (ignore errors) | `=AGGREGATE(9, 6, C2:C500)` | `9` = `SUM`, `6` = ignore error values |

> **Critical Precision Guard:** Use `=ROUND(SUM(tblJournal[Debit]) - SUM(tblJournal[Credit]), 2) = 0` for accounting checks to avoid IEEE-754 floating-point residues like `1.13E-13`.

---

## 3. Core Dynamic Array Functions (Excel 365 / 2021+)

Every formula below spills automatically from a single anchor cell. **Never** put dynamic array formulas inside an official `Ctrl+T` Excel Table column (causes `#SPILL!` because Tables do not allow multi-row spills per cell).

| Function | Exact Pattern | Purpose |
| :--- | :--- | :--- |
| `FILTER` | `=FILTER(tblSales, (tblSales[Region]=G2)*(tblSales[Amount]>=1000), "No records")` | Multi-condition AND (`*`), OR (`+` wrapped in `((a)+(b))>0`) |
| `UNIQUE` | `=UNIQUE(tblSales[Customer])` | Distinct list (`by_col=FALSE`, `exactly_once=FALSE`) |
| `UNIQUE` (non-duplicated only) | `=UNIQUE(tblSales[ID], FALSE, TRUE)` | Flags IDs appearing **exactly once** |
| `SORT` | `=SORT(FILTER(tblSales, tblSales[Year]=2026), 4, -1)` | Sort col `4` descending (`-1`) |
| `SORTBY` | `=SORTBY(tblEmp[Name], tblEmp[Dept], 1, tblEmp[Salary], -1)` | Multi-level sort without exposing sort key columns |
| `SEQUENCE` | `=SEQUENCE(12, 1, 1, 1)` | Generates `1..12`; calendar dates: `=SEQUENCE(EOMONTH(A1,0)-A1+1, 1, A1)` |
| `CHOOSECOLS` | `=CHOOSECOLS(tblSales, 1, 3, 6)` | Picks non-adjacent columns (negative indexes count from right) |
| `CHOOSEROWS` | `=CHOOSEROWS(SORT(tblSales, 5, -1), 1, 2, 3, 4, 5)` | Top 5 rows |
| `TAKE` / `DROP` | `=TAKE(SORT(tblSales, 5, -1), 10)` / `=DROP(tblSales[#All], 1)` | Top-N rows or strip header row |
| `VSTACK` | `=VSTACK(tblQ1, tblQ2, tblQ3, tblQ4)` | Stack regional/quarterly tables vertically (wrap in `FILTER` to drop blank rows) |
| `HSTACK` | `=HSTACK(tblSales[OrderID], tblSales[Customer], tblSales[Amount])` | Combine columns side by side into one spilled output |
| `TOCOL` / `TOROW` | `=TOCOL(B2:E10, 3)` | Flatten 2D matrix to 1 column (`3` = ignore blanks & errors) |
| `WRAPROWS` / `WRAPCOLS` | `=WRAPROWS(A2:A25, 4, "")` | Reshape 1D list into 4-column card grid |
| `EXPAND` | `=EXPAND(A2:B5, 10, 2, 0)` | Pad dynamic array to fixed matrix size for downstream templates |

### 3.1 Reference an Entire Spill Range with `#`
```excel
=SUM(D2#)
=COUNTA(UNIQUE(tblSales[Customer]))
=SORT(UNIQUE(FILTER(tblSales[City], tblSales[Region]=A2)))
```
Use `D2#` inside `Data Validation > List` sources (`=$D$2#`) for self-expanding dropdown lists!

---

## 4. `OFFSET` Dynamic Ranges vs Non-Volatile `INDEX:INDEX` & `TRIMRANGE`

*Distilled from Fathy Kasim Ep 1–2 (`lORZn0ffjR8`, `Wx3cGXWj0HI`), Leila Gharani (`RPTQjbk2qy4`), and Computergaga (`euzheB5BfTQ`).*

| Goal | Classic `OFFSET` (Volatile!) | **Pro Non-Volatile `INDEX:INDEX` / `TRIMRANGE`** |
| :--- | :--- | :--- |
| **Dynamic full column** | `=OFFSET($C$2,0,0,COUNTA($C$2:$C$5000),1)` | `=$C$2:INDEX($C$2:$C$5000,COUNTA($C$2:$C$5000))` *(or M365 `=$C$2.:.$C$5000`!)* |
| **Rolling last `N` months** | `=SUM(OFFSET($C$2,COUNTA($C$2:$C$13)-$G$1,0,$G$1,1))` | `=SUM(INDEX($C$2:$C$13,COUNTA($C$2:$C$13)-$G$1+1):INDEX($C$2:$C$13,COUNTA($C$2:$C$13)))` |
| **1-cell horizontal shift** | `=OFFSET(A1, MATCH(E1,A:A,0)-1, 3)` | `=INDEX(D:D, MATCH(E1,A:A,0))` *(never shifts on insert!)* |

- **Why avoid `OFFSET` / `INDIRECT` in large models (`>50k` cells):** Both are **volatile** — Excel recalculates them and every downstream dependent cell on **every** keystroke anywhere in the workbook! Use **`Ctrl+T` Tables**, **`INDEX:INDEX`**, or **`TRIMRANGE` dot-operator (`A1:.A5000`)** whenever possible; keep `OFFSET` only for chart-named ranges in legacy Excel 2016/2019 templates.

---

## 5. Multi-Criteria Dynamic Search Engine (365 + Legacy)

*Distilled from Fathy Kasim Ep 4, 6, 7 (`MaqGLRZucVc`, `lJqCm5Md-MA`, `jhZ-EBP8EG0`) — proven live in `templates/Excel_Advanced_Pro_Mastery_System.xlsx`.*

### 5.1 Excel 365 / 2021+ Wildcard Search Engine (Zero Helper Columns)
Criteria cells: `C7` (keyword, blank = all), `F7` (Region dropdown, blank = all), `H7` (Status dropdown, blank = all), `J7` (Min Amount).
```excel
=SORT(
  FILTER(
    tblTx,
    ISNUMBER(SEARCH($C$7, tblTx[Customer]&" "&tblTx[Product]&" "&tblTx[Rep]))
    * (($F$7="")+(tblTx[Region]=$F$7)>0)
    * (($H$7="")+(tblTx[Status]=$H$7)>0)
    * (tblTx[NetRevenue]>=$J$7),
    "No matching records"
  ),
  16, -1
)
```
- **Why `(($F$7="")+(col=$F$7))>0` instead of `IF(...)`:** Works natively inside `SUMPRODUCT` KPI cards too without CSE errors on older Excel versions!
- **Top-N capping:** Wrap in `TAKE(..., 20)` on Current Channel builds (test availability first!).

### 5.2 Legacy Excel 2016/2019 Fallback (No `FILTER`)
1. Helper column `Z`: `=IF(AND(ISNUMBER(SEARCH($C$7,F7&" "&H7)),OR($F$7="",E7=$F$7)),MAX($Z$6:Z6)+1,"")`
2. Output row `k` (`1,2,3...`): `=IFERROR(INDEX(A$7:A$156,MATCH(ROW(A1),$Z$7:$Z$156,0)),"")`

---

## 6. 4-Way Lookup Showdown (Left & 2-Way Lookups)

*Distilled from Jawish Ep 26–28 (`kG7hRH3GHMI`, `J020WA5zRiY`, `TLjj3zCGopA`) & Fathy Kasim Ep 8, 17 (`SgoNPvSyvZk`, `wwRYplMme1c`).*

| Pattern | Exact Formula | Left Lookup? | Insert-Col Safe? | Min Excel |
| :--- | :--- | :---: | :---: | :--- |
| **`XLOOKUP`** | `=XLOOKUP($I$7, tblProducts[Product], tblProducts[Category], "Missing")` | ✅ | ✅ | 2021 / 365 |
| **`INDEX / MATCH`** | `=IFNA(INDEX(tblProducts[Category], MATCH($I$7, tblProducts[Product], 0)), "Missing")` | ✅ | ✅ | All |
| **`VLOOKUP + CHOOSE`** | `=VLOOKUP($I$7, CHOOSE({1,2}, tblProducts[Product], tblProducts[Category]), 2, FALSE)` | ✅ | ✅ | All (use `Formula2` in COM) |
| **`VLOOKUP + MATCH`** | `=VLOOKUP($I$7, tblProducts[[Product]:[UnitCost]], MATCH(J$6, tblProducts[[#Headers],[Product]:[UnitCost]], 0), FALSE)` | ❌ | ✅ | All |

---

## 7. `GROUPBY` / `PIVOTBY` Build-Compatibility Guard

> **Empirically Verified (Excel 16.0 Build `20326`):** `=_xlfn.GROUPBY(...)` and `=_xlfn.PIVOTBY(...)` return **`#NAME?`** on builds that lack the Insiders/Current-Channel function roll-out. **ALWAYS** test in the target Excel build before shipping!
- **365 Current/Insiders:**
  ```excel
  =GROUPBY(tblTx[Region], tblTx[NetRevenue], SUM, 3, 1)
  =PIVOTBY(tblTx[Region], tblTx[Category], tblTx[NetRevenue], SUM)
  ```
- **Universal Build-Safe Fallback (All Excel 2021/365 Builds, Zero `#NAME?`):**
  1. Spill unique keys in `B23`: `=SORT(UNIQUE(tblTx[Region]))`
  2. Next columns: `=SUMIFS(tblTx[NetRevenue], tblTx[Region], B23)` and `=COUNTIFS(tblTx[Region], B23, tblTx[Status], "Closed Won")`!

---

## 8. 3D References & Sandwich-Sheet Consolidation

*Distilled from Jawish Lesson 5 (`Eq0viHPz3YU`) — proven live on `Summary_3D` in `Excel_Advanced_Pro_Mastery_System.xlsx`.*
```excel
=SUM(Branch_A:Branch_C!C7)
=AVERAGE(Start_Tab:End_Tab!D12)
```
- **Sandwich Pattern:** Place blank hidden/subtle tabs named `Start` and `End` flanking all branch/monthly sheets (`=SUM(Start:End!C7)`). Inserting a new branch tab **between** `Start` and `End` updates every total automatically!
- **Functions Supporting 3D Refs:** `SUM`, `AVERAGE`, `COUNT`, `COUNTA`, `MAX`, `MIN`, `PRODUCT`, `STDEV.S`, `VAR.S`.
- **NOT Supported in 3D Refs (`#VALUE!`):** `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`, `XLOOKUP`, `VLOOKUP`, `INDEX`. For conditional multi-sheet aggregation, use `VSTACK` + `SUMIFS`/Power Query Append!

---

## 9. Complete What-If Analysis Suite (`Data > What-If Analysis`)

*Distilled from Jawish Ep 15–17 (`RTXWKpxRwJE`, `HPjSIa4bkUM`, `0eRAKlECs78`), Leila Gharani (`4VuO1lO6USo`, `dRm5MEoA3OI`) & Kenji Explains (`oBs4GoubFcY`).*

| Tool | Best Use Case | Key Trap & Guard |
| :--- | :--- | :--- |
| **1-Var / 2-Var Data Table** | Sensitivity matrix (e.g., Price × Volume → EBIT) | **MUST** share same sheet as input cells; enable `Automatic except for data tables` on huge models (`F9` to refresh) |
| **Goal Seek (`الاستهداف`)** | Solve 1 input cell for 1 exact target output (`Profit = $650K`) | Only 1 variable, linear/smooth curves only; fails silently if formula is non-differentiable or stepped (`IF`/`ROUND`) |
| **Scenario Manager (`السيناريو`)** | Save named bundles (`Downside`, `Base`, `Upside`) + Summary Report | Name every changing cell first (`UnitPrice`, `Volume`) so Scenario Summary report reads cleanly instead of `$C$7`! |
| **Solver Add-in** | Multi-variable optimization with constraints (`<=`, `>=`, `int`, `bin`) | Load via `File > Options > Add-ins > Solver`. Choose **Simplex LP** (linear = guaranteed global optimum!), **GRG Nonlinear** (smooth), **Evolutionary** (non-smooth/IF/LOOKUP) |

---

## 4. Pivot-Free Dynamic Aggregations: `GROUPBY` & `PIVOTBY` (Excel 365)

Formula-driven equivalents of PivotTables that recalculate **instantly** with zero `Refresh All` step.

### 4.1 `GROUPBY` Syntax & Recipes
```excel
=GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship])
```
- **Sales by Region with headers, Grand Total, sorted descending by col 2:**
  ```excel
  =GROUPBY(tblSales[Region], tblSales[Amount], SUM, 3, 1, -2)
  ```
  - `field_headers = 3`: Yes, show headers.
  - `total_depth = 1`: Grand total at bottom (`2` = Grand + Subtotals; `0` = none; `-1` = top).
  - `sort_order = -2`: Sort descending by column `2` (Values).
- **Multiple aggregations via `HSTACK`:**
  ```excel
  =GROUPBY(tblSales[Category], tblSales[Amount], HSTACK(SUM, AVERAGE, COUNT), 3, 1, -2)
  ```
- **Filtered `GROUPBY` (only Closed deals):**
  ```excel
  =GROUPBY(tblSales[Rep], tblSales[Amount], SUM, 3, 1, -2, tblSales[Status]="Closed")
  ```
- **Share of Total (`PERCENTOF`):**
  ```excel
  =GROUPBY(tblSales[Region], tblSales[Amount], HSTACK(SUM, PERCENTOF), 3, 1, -2)
  ```

### 4.2 `PIVOTBY` Syntax & Recipe
```excel
=PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order], [col_total_depth], [col_sort_order], [filter_array])
```
- **Matrix of Region (rows) × Year (columns) revenue:**
  ```excel
  =PIVOTBY(tblSales[Region], YEAR(tblSales[Date]), tblSales[Amount], SUM, 3, 1, -2, 1, 1)
  ```
- **Guard:** Ensure `tblSales[Date]` contains true numeric Excel dates (not text) so `YEAR(...)` never returns `#VALUE!`. Note: `GROUPBY`/`PIVOTBY` require current Microsoft 365 Excel — avoid them when sending files to Excel 2016/2019 recipients (use PivotTables or `SUMIFS` instead).

---

## 5. `#SPILL!`, `#N/A` & Formula Error Debugging Matrix

| Error | Root Cause | Fast Fix |
| :--- | :--- | :--- |
| **`#SPILL!`** | Non-empty cell, merged cell, or Excel Table blocking spill path | Click error badge -> `Select Obstructing Cells` -> clear/unmerge; move formula **outside** `Ctrl+T` Table |
| **`#N/A`** | Lookup key not found, trailing/NBSP spaces, text-vs-number mismatch (`"100"` vs `100`) | Run `TRIM(SUBSTITUTE(cell, CHAR(160), " "))`; verify `ISNUMBER` on both keys; use `XLOOKUP`'s 4th arg `[if_not_found]` |
| **`#VALUE!`** | Text inside arithmetic, mismatched array sizes, or bad date string | Inspect via `Formulas > Evaluate Formula`; rescue text numbers with `NUMBERVALUE` or `--cell` |
| **`#NAME?`** | Misspelled function, missing quotes, or Excel 365 function opened in older Excel (`_xlfn.XLOOKUP`) | Check Excel version; swap to `INDEX/MATCH` or `SUMIFS` for legacy recipients |
| **`#REF!`** | Deleted row/column/sheet or out-of-bounds `OFFSET`/`INDEX` | Undo or relink; eliminate fragile hard cell refs via `Ctrl+T` structured refs |
| **`#DIV/0!`** | Denominator is `0` or empty | Wrap numerator/denominator: `=IF(den=0, 0, num/den)` or `IFERROR(..., 0)` only on division |
| **`#NUM!`** | `DGET` matched 2+ rows, negative root, or `IRR` failed to converge | Use `FILTER` instead of `DGET`; provide initial guess to `IRR`/`XIRR` |
| **`#CALC!`** | Empty array result (e.g., `FILTER` matched zero rows without 3rd arg) | Always supply `[if_empty]` argument in `FILTER(..., "No results")` |
| **`###`** | Column too narrow or negative date/time result | Double-click column border (or widen >= content + 3 chars); verify `End >= Start` |

**Keyboard Debugging Shortcuts:**
- `Ctrl + ~` (backtick/tilde): Toggle Show Formulas across the entire sheet.
- `F9` (inside Formula Bar on highlighted sub-expression): Evaluate snippet in place (press **`Esc`** afterward — **never** `Enter`, or you overwrite the formula with a constant!).
- `Ctrl + [` / `Ctrl + ]`: Jump to direct precedents / dependents.
- `Alt + M + P` / `Alt + M + D` / `Alt + M + A + A`: Trace Precedents / Dependents / Remove Arrows.
- `Alt + M + V`: Open `Evaluate Formula` dialog.

---

## 6. International Locale Safety (`,` vs `;` Separators)

Excel stores formulas internally in US English XML (`en-US`), so Excel translates function names and separators automatically **when opening an `.xlsx`**. However, **typing or pasting formulas** into UI, documentation, or scripts must match the user's OS/Excel locale:

| Setting | US / UK / GCC English (`en-US`) | Continental EU / Most Arabic Locales (`ar-*`, `fr-FR`, `de-DE`) |
| :--- | :--- | :--- |
| Decimal separator | `.` (`1250.50`) | `,` (`1250,50`) — *or `.` in some GCC Arabic configs* |
| Argument separator | `,` (`=IF(A1>0,"Yes","No")`) | `;` (`=IF(A1>0;"Yes";"No")`) |
| Horizontal array literal | `{1,2,3}` | `{1\2\3}` (varies by locale; check `Control Panel > Region`) |
| Date literals in `SUMIFS` | Avoid `"1/5/2026"` strings! | Always use `DATE(2026,1,5)` or cell reference — **locale-proof!** |
| `TEXT()` format codes | `"yyyy-mm-dd"` | Localized on some non-English builds (`jjjj` DE, `aaaa` FR); prefer numeric cell formatting over `TEXT()` when possible |

**OpenXML / Python (`openpyxl`) Rule:** Always write **US English function names and comma `,` separators** (e.g., `=XLOOKUP(...)` with `_xlfn.XLOOKUP` prefix when written via `openpyxl` — see `excel-ai-copilot-python-and-openpyxl`).

---

## Source Attribution
- Preserved legacy craft: *Top 10 Most Important Excel Formulas* (The Organic Chemistry Tutor), *اهم المعادلات الاحصائية في الاكسل* (Mohamed Al Assaal), *`DGET` lookup* (`IDEA-0147`, Excel Online), *Small Business Inventory/Sales/Profit* (`IDEA-0416`, Tech Table Tutor), *Daily Activity Tracker* (`IDEA-0061`, Spreadsheet Life).
- Modern Excel 365 extensions (`XLOOKUP`, `FILTER`, `GROUPBY`, `PIVOTBY`, `LET`, `LAMBDA`, `REGEX*`) reflect standard Microsoft 365 Excel specifications.

---

## 7. Modern Excel 2024–2026 Functions & Version Compatibility Guard (`v1.6`)

| Function | Purpose & Copy-Ready Example | Compatibility Caveat |
| :--- | :--- | :--- |
| **`GROUPBY`** | Formula-driven summary table (updates **instantly**, zero Pivot `Refresh`!): `=GROUPBY(tbl[Region], tbl[Sales], SUM, 3, 1, -2)` | **M365 Current Channel only** (`#NAME?` in Excel 2016/2019/older build 20326!) |
| **`PIVOTBY`** | Full 2D formula cross-tab (rows × cols): `=PIVOTBY(tbl[Region], tbl[Category], tbl[Sales], SUM, 3, 1)` | Same — **always verify host Excel build before shipping!** |
| **`PERCENTOF`** | Category share inside `GROUPBY`/`PIVOTBY`: `=GROUPBY(tbl[Cat], tbl[Sales], PERCENTOF)` | M365 only |
| **`TRIMRANGE` / `.:.`** | Strip trailing empty rows/cols from whole-column refs **without slow full-column scans**: `=SUM(TRIMRANGE(B:B))` or dot-ref `=B.:.B` | M365 only *(legacy fallback: `Ctrl+T` Table ref `tbl[Col]`!)* |
| **`REGEXTEST` / `REGEXEXTRACT` / `REGEXREPLACE`** | Native regex validation & extraction: `=REGEXEXTRACT(A2, "[A-Z]{3}-\d{4}")` | M365 only *(legacy fallback: `Power Query` or VBA `VBScript.RegExp`!)* |
| **`=PY(...)`** | Native cloud Python (`pandas`/`NumPy`/`seaborn`) in-grid | M365 Business/Enterprise (`#BLOCKED!` offline!) |

> **Golden Compatibility Rule (Verified Live on Build `20326`!):** When delivering `.xlsx`/`.xlsm` files to unknown client Excel installs OR generating via `openpyxl`, default to **universal functions (`SUMIFS`, `COUNTIFS`, `INDEX/MATCH`, `IFERROR`, `SUMPRODUCT`)** so recipients never hit `#NAME?` or `_xlfn.` errors. Unlock `GROUPBY`/`PIVOTBY`/`TRIMRANGE`/`REGEX*` only after confirming **Microsoft 365 Current Channel** during the Discovery Gate!
