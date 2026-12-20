# Merges, Custom M Functions, Parameters, Query Folding & Data Model Load

Advanced Power Query engineering: 6 join kinds, `Reference` vs `Duplicate`, reusable M functions, cell-driven parameters, Query Folding optimization, Star Schema normalization, and bypassing Excel's `1,048,576`-row limit via the Data Model.

---

## 1. Merge Queries — 6 Join Kinds & 2D Compound Lookups

**Sources:** `IDEA-0345` (AAA Excel's Power); `IDEA-0091` (Josh Aharonoff — Your CFO Guy).

| Join Kind | Rows Returned | Classic Business Use Case |
| :--- | :--- | :--- |
| **`Left Outer`** *(default)* | All left + matched right | Lookup `Department` / `Category` into `Sales` (replaces `VLOOKUP`) |
| **`Right Outer`** | All right + matched left | Audit master catalog coverage vs transactions |
| **`Full Outer`** | All rows from both tables | Full reconciliation between Bank Statement & GL |
| **`Inner`** | Only matching keys | Validated transactions present in both ERP & POS |
| **`Left Anti`** | Left rows with **NO** match on right | Missing SKUs, unpaid invoices, orphan IDs! |
| **`Right Anti`** | Right rows with **NO** match on left | Inactive customers, dead-stock SKUs with zero sales! |

- **2D Compound-Key Merge (Replaces `VLOOKUP + MATCH`):** Hold `Ctrl` and select **multiple key columns in the exact same order** in both tables (e.g., `Product` `1` + `Color` `2` matching `Product` `1` + `Color` `2`).
- **Speed Tip:** Before merging, confirm lookup key columns are trimmed, upper/lowercased identically, and **unique** on the dimension/right side — duplicate keys multiply Fact rows silently!

---

## 2. `Duplicate` vs `Reference` Branching

| Operation | Behavior | When to Use |
| :--- | :--- | :--- |
| **`Duplicate`** | Copies all Applied Steps into an independent fork | Only when you intentionally need an isolated branch unaffected by upstream fixes |
| **`Reference`** *(Default!)* | Single `Source = BaseQuery` step pointing to parent output | Branching reports (`All Sales` -> `Bikes Monthly`) and creating Star Schema Dimension tables (`IDEA-0041`). **Parent edits cascade automatically!** |

---

## 3. Reusable Custom M Functions & `Invoke Custom Function`

**Source:** *Use Power Query Better Than 99% Of People* (Goodly — `IDEA-0118`).

### 3.1 Clean Multi-Sheet Workbook Function (`fnCleanSheet`)
1. Clean **one** sample sheet inside Power Query until perfect.
2. Wrap in `(tbl as table) as table => let ... in ...` inside a Blank Query named **`fnCleanSheet`**:
   ```powerquery
   (tbl as table) as table =>
   let
       SkipTop   = Table.Skip(tbl, 2),
       Promoted  = Table.PromoteHeaders(SkipTop, [PromoteAllScalars = true]),
       NoBlanks  = Table.SelectRows(Promoted, each [OrderID] <> null and [OrderID] <> ""),
       Trimmed   = Table.TransformColumns(NoBlanks, {{"Customer", Text.Trim, type text}}),
       Unpivoted = Table.UnpivotOtherColumns(Trimmed, {"OrderID", "Customer"}, "Month", "Sales"),
       Typed     = Table.TransformColumnTypes(Unpivoted, {{"Sales", Currency.Type}, {"Month", type text}})
   in
       Typed
   ```
3. In the parent workbook query (`Excel.Workbook(File.Contents(pPath), null, true)`), filter `[Kind] = "Sheet"`, add column **`Add Column > Invoke Custom Function`** -> pick **`fnCleanSheet`** passing `[Data]`, remove old columns, and **Expand**!

### 3.2 Reusable Parameter Reader (`fnGetParam`)
Read **any** named Excel Table cell (`tblParams` with columns `Name` | `Value`) cleanly:
```powerquery
(paramName as text) as any =>
let
    Source = Excel.CurrentWorkbook(){[Name = "tblParams"]}[Content],
    Match  = Table.SelectRows(Source, each [Name] = paramName),
    Val    = if Table.IsEmpty(Match) then null else Match{0}[Value]
in
    Val
```
Usage anywhere in M: `Folder.Files(fnGetParam("InputFolder"))` or `Table.SelectRows(Prev, each [OrderDate] >= Date.From(fnGetParam("StartDate")))`.

---

## 4. Dynamic Cell-Driven Filtering (`Drill Down` Pattern — `IDEA-0345`)

No-M-code alternative for single-parameter sheets:
1. Put the filter value (e.g., `2026-01-01` or `"Riyadh"`) into a **1-cell Excel Table** (`Ctrl + T`).
2. `Data > From Table/Range` -> inside Power Query right-click the single cell -> **`Drill Down`** (converts table into scalar value query, e.g., `pCategory`).
3. Inside the main query's filter step, reference `pCategory` inside `Table.SelectRows(...)`:
   ```powerquery
   = Table.SelectRows(#"Changed Type", each [Category] = pCategory)
   ```
4. **Privacy-Level Guard:** If combining external files with `Excel.CurrentWorkbook()`, ignore/configure `Data Source Settings > Edit Permissions > Organizational` (or `Options > Privacy > Always ignore Privacy Level settings` for trusted local-only workbooks) to eliminate `Formula.Firewall` errors.

---

## 5. Query Folding (Database / SQL / OData Speed)

**Query Folding** pushes Power Query transformations back to the **source SQL server** so Excel downloads only the filtered/aggregated result instead of millions of raw rows.

- **How to Verify:** Right-click any step in `Applied Steps` -> if **`View Native Query`** is clickable (not grayed out), that step **folds**!
- **Foldable Steps (push early!):** `Filter Rows`, `Select/Remove Columns`, `Sort`, `Group By`, `Merge` (same SQL source), `Rename`, simple `Data Type` changes.
- **Folding Breakers (push to the END!):** `Index Column`, `Custom Column` calling non-SQL M functions (`Text.Regex`, `fnCleanSheet`), `Combine/Append` across mixed sources, `Table.Buffer`, `Promote Headers` on SQL views.
- **Order Rule:** Filter rows + remove unused columns **FIRST**, then apply folding-breaking M steps **LAST**.
- **`Table.Buffer` Caveat:** Buffers a table into RAM — useful *only* right before `Remove Duplicates` (after `Sort`) or small repeated `Merge` lookups; **never** buffer a `3M`-row table on low-RAM machines!

---

## 6. Star Schema Normalization Inside Power Query (`IDEA-0041` — Maven Analytics)

Splits a redundant flat export (**~75% repeated text attributes**, cutting 1M+ duplicate values!) into lean **Fact + Dimension** tables:
1. Load raw flat transaction table (`stgTransactions`, `Enable Load = OFF`).
2. **`Reference`** `stgTransactions` -> `DimCustomers` / `DimProducts` / `DimStores`:
   - Keep `KeyID` + dependent attributes (`Remove Other Columns`).
   - `Remove Duplicates` on `KeyID` (check `Unique == Distinct`!).
   - `Sort Ascending`.
3. **`Reference`** `stgTransactions` -> `FactSales`:
   - Keep **only** Foreign Keys + Dates + Numeric Measures (`Qty`, `UnitPrice`, `Discount`, `Amount`).
   - Delete descriptive text columns (now linked in Dimensions!).
4. Load all Dimensions + Fact to **Data Model**, wire `1-to-Many` relationships in Power Pivot (`excel-pivot-tables-data-model-and-dax`), and analyze with PivotTables or `CUBEVALUE`.

---

## 7. Memory & Refresh Optimization (`Close & Load To...`)

**Sources:** `PQ #2` (excelisfun — `IDEA-0371`); `IDEA-0091` (Josh Aharonoff); `IDEA-0345`.

| Output Need | `Close & Load To...` Setting | Benefit |
| :--- | :--- | :--- |
| Staging / parent query | **`Only Create Connection`** *(unchecked Data Model)* | Zero bloat, fast upstream reuse |
| `<=1M` rows feeding 1 PivotTable | **`PivotTable Report`** directly | **Single storage** in Pivot Cache — eliminates double RAM + double refresh! |
| **`>1,048,576` / `3M+` rows** or multi-table Star Schema | **`Only Create Connection`** + ✅ **`Add this data to the Data Model`** | Bypasses Excel's **`1,048,576` row limit** via xVelocity/VertiPaq compression + unlocks **DAX**! |
| Clean export table for end users | **`Table`** | Use only when users need row-level sheet output |

**Monthly Refresh Workflow:** Drop next month's CSV/XLSX into the watched folder -> click **`Data > Refresh All`** (`Ctrl + Alt + F5`). Verify `Query Properties > Background refresh` is **OFF** if VBA macros run immediately after refresh!

---

## 8. Multi-Tool Analytics Capstone & Scaling Boundary

- **Stay in Excel + Power Query:** Recurring CSV/XLSX/Access/PDF/SAP exports, operational dashboards, and up to a few million rows in the Data Model.
- **Escalate to Power BI:** Cloud publishing, RLS security, multi-user web portals, scheduled gateway refresh, or very large semantic models.
- **Integrated Capstone (`IDEA-0374` — Sahm Academy / `rabie hodab`):** `Excel` (inspect/clean) -> `Python` (NumPy/Pandas derived KPIs) -> `SQL` (7 structured views) -> `Power BI` (executive dashboard).
- **Catalog-Only References (no expanded transcripts in source packs):** Chandoo 30-min PQ, Leila Gharani 25-min PQ, Pivotalstats, Mo Chen, MyOnlineTrainingHub 9-min, Guy in a Cube, TutorialsPoint, عصام الصياد, ESHRA7, Mazen Analytics, Goodly Case Study, Mahmoud Osman, Satish Dhawale, Accounts Expert, ALMUNTHIR SAFFAN (`16 Power Query`).
