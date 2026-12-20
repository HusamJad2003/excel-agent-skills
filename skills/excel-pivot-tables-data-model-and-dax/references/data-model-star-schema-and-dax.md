# Excel Data Model, Power Pivot Star Schema, DAX & CUBE Functions

Production modeling guide for connecting multi-table Star Schemas inside Excel's **Power Pivot** engine (`xVelocity`/VertiPaq), writing clean **DAX** measures, building Time Intelligence KPIs, and feeding freeform executive dashboards via **`CUBEVALUE`**.

---

## 1. Enabling Power Pivot & Building the Star Schema

### 1.1 Enable Power Pivot Tab (Excel 2016+ / 365 Desktop)
`File > Options > Add-ins` -> bottom **`Manage: COM Add-ins`** -> **`Go...`** -> check **`Microsoft Power Pivot for Excel`** -> `OK`.
*(Opens the **`Power Pivot`** tab -> **`Manage`** opens the Data Model window.)*

### 1.2 Star Schema Architecture Rules (Golden Model)
Load cleaned tables from Power Query via **`Only Create Connection` + `Add this data to the Data Model`**.

```text
   DimCalendar (Date PK) ──┐
   DimCustomer (CustID PK) ├──► 1:* (single-direction) ──► FactSales (Keys + Qty + Amount)
   DimProduct  (SKU PK)    ├──► 1:* (single-direction) ──►
   DimStore    (StoreID PK)┘
```
- **Dimension tables (`Dim*`):** Short, wide descriptive lookup tables with **100% unique, non-null Primary Key** (`CustID`, `SKU`, `Date`).
- **Fact tables (`Fact*`):** Tall, narrow event tables holding **only Foreign Keys + numeric measures** (`Qty`, `UnitPrice`, `Discount`, `Cost`). Zero repeated product names/addresses!
- **Diagram View Relationships:** Drag `FactSales[SKU]` → `DimProduct[SKU]`. Verify:
  - **`1` side** = `DimProduct` (unique key)
  - **`*` side** = `FactSales` (many rows)
  - **Arrow direction** points **`Dim` → `Fact`** (filters flow DOWNHILL from lookup to transactions!).
- **Mark as Date Table (Required for Time Intelligence!):** In Power Pivot Data View, select `DimCalendar` -> **`Design > Date Table > Mark as Date Table`** -> choose `Date` (must be **gap-free** from Jan 1 of earliest year through Dec 31 of latest year, zero duplicates, zero blanks!).
- **Hide Foreign Keys in Client Tools:** Right-click `FactSales[SKU]`, `[CustID]`, `[StoreID]` -> **`Hide from Client Tools`** so users always slice from `Dim*` tables!

---

## 2. DAX Essentials — Measures vs Calculated Columns

| Property | **Measure** (Preferred!) | **Calculated Column** |
| :--- | :--- | :--- |
| Evaluation | Computed **at query time** inside filter context | Computed **at refresh time**, stored row-by-row in RAM |
| Memory Cost | Zero storage | Eats model RAM (especially on 3M+ row Fact tables!) |
| Best For | Totals, ratios, margins, YoY %, YTD, dynamic KPIs | Row-level categories/buckets needed on Slicers or Axis (e.g., `Price Band`, `Day Name`) |
| Golden Rule | **Always** write **explicit Measures** — never drag raw Fact columns into `Values` (`Implicit Measures`)! | Push static row columns upstream into **Power Query** when possible! |

---

## 3. Core Production DAX Pattern Library

### 3.1 Aggregations, Iterators (`SUMX`), Ratios (`DIVIDE`) & Lookups (`RELATED`)
```dax
// Basic explicit sum
Total Revenue :=
SUM ( FactSales[NetAmount] )

// Row-by-row iterator when no precomputed LineTotal exists
Gross Sales :=
SUMX (
    FactSales,
    FactSales[Qty] * FactSales[UnitPrice] * ( 1 - FactSales[Discount] )
)

// Safe margin ratio (NEVER use bare `/`!)
Gross Margin % :=
DIVIDE ( [Total Revenue] - [Total Cost], [Total Revenue], 0 )

// Unique customers (orders magnitude faster than Excel UNIQUE+COUNTA on 3M rows!)
Active Customers :=
DISTINCTCOUNT ( FactSales[CustomerID] )

// Pulling parent Dimension attribute inside a Fact row context
Unit List Price :=
SUMX ( FactSales, FactSales[Qty] * RELATED ( DimProduct[ListPrice] ) )

// Conditional bucket label using VAR + SWITCH(TRUE())
Performance Tier :=
VAR Rev = [Total Revenue]
RETURN
    SWITCH (
        TRUE (),
        Rev >= 100000, "Tier 1 - Flagship",
        Rev >= 25000,  "Tier 2 - Growth",
        Rev > 0,       "Tier 3 - Emerging",
        "Inactive"
    )
```
*(In Excel Power Pivot Measure Dialog, omit the `MeasureName :=` prefix — put the name in the **`Measure Name`** box and paste only the expression after `:=`!)*

### 3.2 Filter Context Mastery (`CALCULATE`, `ALL`, `ALLEXCEPT`, `FILTER`, `KEEPFILTERS`)
```dax
// Override filter context (simple predicate)
Online Revenue :=
CALCULATE ( [Total Revenue], DimChannel[Channel] = "Online" )

// % Share of ALL regions (use REMOVEFILTERS / ALL to clear slicer/row filter!)
Region Share % :=
DIVIDE (
    [Total Revenue],
    CALCULATE ( [Total Revenue], ALL ( DimStore[Region] ) ),
    0
)

// % Share keeping Store Group slicer active
Share Within Group % :=
DIVIDE (
    [Total Revenue],
    CALCULATE ( [Total Revenue], ALLEXCEPT ( DimStore, DimStore[StoreGroup] ) ),
    0
)

// Complex multi-column condition or measure filter via FILTER
High Value Orders :=
CALCULATE (
    DISTINCTCOUNT ( FactSales[OrderID] ),
    FILTER ( FactSales, FactSales[Qty] >= 10 && FactSales[Discount] = 0 )
)
```

### 3.3 Time Intelligence (Requires Marked Gap-Free `DimCalendar`!)
```dax
Revenue YTD :=
TOTALYTD ( [Total Revenue], DimCalendar[Date] )

Revenue LY :=
CALCULATE ( [Total Revenue], SAMEPERIODLASTYEAR ( DimCalendar[Date] ) )

YoY Growth % :=
VAR Curr = [Total Revenue]
VAR Prev = [Revenue LY]
RETURN
    DIVIDE ( Curr - Prev, Prev, BLANK () )

Revenue Last 3M :=
CALCULATE (
    [Total Revenue],
    DATESINPERIOD ( DimCalendar[Date], MAX ( DimCalendar[Date] ), -3, MONTH )
)

Prior Month Revenue :=
CALCULATE ( [Total Revenue], DATEADD ( DimCalendar[Date], -1, MONTH ) )
```
- **Guard:** Always wrap `DimCalendar[Year]` / `[Month]` on Pivot axes when using Time Intelligence — mixing `FactSales[OrderDate]` directly breaks `SAMEPERIODLASTYEAR`!
- **Wait for Fiscal Year Ends (e.g., June 30):** `TOTALYTD([Total Revenue], DimCalendar[Date], "6/30")`.

---

## 4. Excel `CUBE` Functions for Freeform Executive Dashboards

Unlike rigid PivotTables, **`CUBEVALUE`** lets you drop **live Data Model DAX KPIs into ANY cell, Bento card, or financial P&L layout** — still controlled by **Excel Slicers**!

### 4.1 Convert Any PivotTable Instantly
1. Build a small Data Model PivotTable with all required Slicers linked (`Slicer_Region`, `Slicer_Year`).
2. Click inside the PivotTable -> **`PivotTable Analyze > OLAP Tools > Convert to Formulas`**.
3. Excel converts every cell into editable `CUBEVALUE` / `CUBEMEMBER` formulas pointing to `"ThisWorkbookDataModel"`!

### 4.2 Hand-Crafted `CUBEVALUE` KPI Card
```excel
=CUBEVALUE(
    "ThisWorkbookDataModel",
    "[Measures].[Total Revenue]",
    Slicer_Region,
    Slicer_Year
)
```
- Check Slicer variable name under **`Slicer > Slicer Settings > Name to use in formulas`**.
- Wrap in `IFERROR(..., 0)` only when empty slicer combinations return `#N/A`? Better: verify valid MDX tuple first (`=CUBEMEMBER("ThisWorkbookDataModel", "[DimStore].[Region].&[Riyadh]")`)!

---

## 5. DAX Performance, Debugging & Hygiene Checklist
- **ALWAYS** use `VAR ... RETURN` to cache sub-expressions once instead of calling `[Total Revenue]` 4 times.
- **ALWAYS** prefer `DIVIDE(a, b, 0)` over `a / b` (handles division-by-zero cleanly in VertiPaq).
- **ALWAYS** filter **single columns** (`DimProduct[Category] = "Bikes"`), NEVER `FILTER(ALL(FactSales), ...)` over a 3M-row table unless strictly needed!
- **NEVER** load `DateTime` timestamps into `DimCalendar` relationships — split to pure `Date` first in Power Query.
- **Verify:** Create a simple validation PivotTable comparing `SUM(FactSales[NetAmount])` vs `[Total Revenue]`, check Grand Total sums under **unfiltered** AND **multi-slicer** states, and confirm `YoY Growth %` matches manual prior-year slice.
