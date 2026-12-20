# Power Query Sources, Profiling, Cleaning, Reshaping & UTF-8 Arabic

Complete Excel Power Query (`Get & Transform`) extraction and cleaning runbook preserving 100% of prior ETL craft plus PDF import, `~$` temp-file guards, and Arabic UTF-8 M recipes.

---

## 1. Foundations, 3-Stage Pipeline & 5-Tab Editor

**Sources:** *كورس باوركويري كامل* (AAA Excel's Power, 17 parts); *Stop Cleaning Excel Data by Hand* (Simon Sez IT); *Beginner's Guide to Excel Get & Transform* (`IDEA-0017`); *Kevin Stratvert* (`IDEA-0243`); *Teacher's Tech* (`IDEA-0072`); *Chandoo* (`IDEA-0045`); *Mohamed Al Assaal* (`IDEA-0304`).

- **Availability:** Native since **Excel 2016** (`Data > Get & Transform Data` / `Data > Get Data`). Excel 2010/2013 require Microsoft's add-in.
- **3-Stage Analytics Pipeline (`IDEA-0045`):** **`C1` Cleaning (Power Query)** -> **`C2` Calculations (DAX / Formulas)** -> **`C3` Charts & Outputs (Pivot / Dashboard)**.
- **5-Tab Power Query Editor:** `File` · `Home` · `Transform` *(in-place)* · `Add Column` *(creates new column)* · `View` *(enable **`Formula Bar`** + profiling; open **`Advanced Editor`** for `let ... in ...`)*.
- **Case Sensitivity:** **M language is strictly case-sensitive** (`Table.SelectRows`, NOT `table.selectrows`; `each`, `if/then/else`, `null`, `true`/`false` are lowercase).
- **Non-Destructive Sandbox (`IDEA-0017`):** Raw sources stay untouched; remove mistakes via `X` in `Query Settings > Applied Steps` (**never** delete early steps without verifying downstream references!).
- **Shared Engine (`IDEA-0118`):** Identical UI and M engine in Excel and Power BI.

---

## 2. Multi-Source Extraction Patterns

| Source Type | Exact UI Path / Production M Pattern | Critical Pitfalls & Guards |
| :--- | :--- | :--- |
| **Current Workbook Table** | `Ctrl + T` (no merged cells, Row 1 headers, no blank rows above) -> `Data > From Table/Range` -> check `My table has headers` -> `OK` | Never use static ranges; Tables auto-expand |
| **External Workbook (Multi-Sheet)** | Blank workbook -> `Data > Get Data > From File > From Workbook` -> select sheets (`Orders`, `People`, `Returns` — `IDEA-0304`) -> **`Transform Data`** | **NEVER** click raw `Load` on uncleaned tabs |
| **Folder of CSV Files** | `Data > Get Data > From File > From Folder` -> **`Transform Data`** -> filter `~$` temp & hidden files -> filter `Extension = .csv` -> extract filename metadata via `Split Column` (`By Delimiter` / `By Number of Characters`) -> Custom Column: `Csv.Document([Content], [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv])` | **Always** set `Encoding=65001` (UTF-8) for Arabic/accented/CJK text! |
| **Folder of Excel Files** | Clean folder with **zero unrelated files** (`IDEA-0301`, ALMUNTHIR SAFFAN) -> `From Folder` -> **filter out `~$*` temp files first!** -> `Combine > Combine Files` -> pick **one common Sheet/Table name** | Every workbook must share exact same Sheet/Table name & headers |
| **PDF Tables (`From PDF`)** | `Data > Get Data > From File > From PDF` -> select `Table001` (or multi-page table) -> **`Transform Data`** -> remove repeated headers (`Filter <> "Invoice Date"`), fill down wrapped rows, fix Arabic/RTL order if reversed | Audit numeric minus signs & wrapped multi-line descriptions! |
| **Web URLs** | `Data > Get Data > From Other Sources > From Web` -> paste URL -> select HTML table (`IDEA-0072`) | Strip timestamps; verify table structure changes won't silently break `Changed Type` |
| **Microsoft Access** | `Data > Get Data > From Database > From Microsoft Access Database` -> auto-detects related tables (`Sales`, `Product`, `Location`) | Select only needed tables; expand relations lazily |
| **SAP / Messy Accounting Exports** | `From Text/CSV` or `From Folder` -> remove banner/total rows via `Skip Rows` + `Filter` -> `Fill Down` GL group labels -> `Applied Steps` (*Leila Gharani*, *Josh Aharonoff* `IDEA-0091`) | Handle trailing minus signs (`"1250.00-"`) via custom M step! |

### 2.1 Mandatory `~$` Temp-File & Hidden-File Exclusion (M Filter)
Whenever someone has an Excel file open in a `From Folder` directory, Windows creates a hidden lock file starting with `~$` (e.g., `~$Sales_2026.xlsx`) that **crashes `Refresh All`**! Put this step **immediately after `Source`**:
```powerquery
FilteredFiles = Table.SelectRows(
    Source,
    each not Text.StartsWith([Name], "~$")
        and ([Attributes]?[Hidden]? <> true)
        and List.Contains({".xlsx", ".xlsm", ".csv"}, Text.Lower([Extension]))
)
```

### 2.2 Preserving Filename Metadata When Combining CSVs (`1M+` Rows Each)
```powerquery
let
    Source = Folder.Files("C:\Data\SalesCSVs"),
    OnlyCSV = Table.SelectRows(Source, each Text.Lower([Extension]) = ".csv" and not Text.StartsWith([Name], "~$")),
    YearCol = Table.AddColumn(OnlyCSV, "Year", each Text.BetweenDelimiters([Name], "_", "."), type text),
    ParseCSV = Table.AddColumn(YearCol, "Data", each Table.PromoteHeaders(Csv.Document([Content], [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]), [PromoteAllScalars=true])),
    KeepCols = Table.SelectColumns(ParseCSV, {"Year", "Data"}),
    Expanded = Table.ExpandTableColumn(KeepCols, "Data", {"OrderID", "OrderDate", "SKU", "Qty", "Price", "Discount"})
in
    Expanded
```

---

## 3. Data Profiling Views (Pre-Aggregation Audit — `IDEA-0038`)

**Source:** *Data Cleaning With Power Query (Better than Excel)* (Kenji Explains).
1. Open Power Query (`Transform Data`).
2. Enable all 3 profiling panes under **`View`**:
   - **`Column quality`** (`Valid` / `Error` / `Empty` %)
   - **`Column distribution`** (**`Unique`** vs **`Distinct`** counts — differences immediately expose duplicate IDs!)
   - **`Column profile`** (min, max, average, std dev, value histogram)
3. **Important:** By default Power Query profiles only the **top 1,000 rows**! Click the bottom status bar **`Column profiling based on top 1000 rows`** -> switch to **`entire data set`** when auditing keys before aggregation.

---

## 4. Core ETL Cleaning & Reshaping Operations

- **Promote Headers:** `Home > Use First Row as Headers` (`Table.PromoteHeaders`).
- **Format & Replace:** `Transform > Format > Trim / Clean / Capitalize Each Word / UPPERCASE / lowercase`; `Replace Values` (also strip non-breaking space `#(00A0)`!).
- **Strip Invisible Chars + NBSP in M:**
  ```powerquery
  Text.Clean(Text.Trim(Text.Replace([CustomerName], Character.FromNumber(160), " ")))
  ```
- **Split Column:** `Home > Split Column` -> `By Delimiter` (or `By Number of Characters`) -> split into **columns** OR **Advanced options > Rows**!
- **Fix Messy Dates & Timestamps:** Convert `Date/Time` -> `Date` (`Transform > Data Type > Date` using **`Using Locale...`**, e.g., `English (United Kingdom)` for `DD/MM/YYYY` on a US PC!).
- **Unpivot Cross-Tabs (`IDEA-0118`, `IDEA-0345`):** Select **fixed ID columns** (e.g., `Product`, `Region`) -> right-click -> **`Unpivot Other Columns`** *(preferred over `Unpivot Columns` so future months `Apr`, `May`, ... auto-unpivot on refresh!)*.
- **Remove Duplicates & Errors:** Select key columns -> `Home > Remove Rows > Remove Duplicates` (buffer first if sort order matters!). Always **inspect** errors (`Keep Errors` on a referenced audit query) before running `Remove Errors`.
- **Group By:** `Transform > Group By` (`Basic` or `Advanced` multi-column + `All Rows` nested table).
- **Append Queries:** `Home > Append Queries > Append Queries as New` (stack matching schemas `2024`/`2025`/`2026` — headers must match **case-sensitively!**).
- **Verify Type Icons:** `ABC` text, `123` whole number, `1.2` decimal, `$` fixed decimal (currency), calendar `Date` — place final `Changed Type` step **once** at the end rather than repeating per edit.

---

## 5. Conditional Columns & Custom Columns (`M`)

### 5.1 UI-Driven Conditional Column (`IDEA-0045` — Chandoo)
`Add Column > Conditional Column` generates ordered `if ... then ... else if ...`:
- Order thresholds **strictly ascending** (`< 50000` then `< 75000`) or **strictly descending** (`>= 100000` then `>= 75000`)!
- **NEVER** put `< 75000` before `< 70000` — makes the second branch unreachable.

### 5.2 Essential M Custom Column Snippets
- **Annualize Hourly Rate (`IDEA-0345` — `52 × 40 = 2080`):**
  ```powerquery
  [salary_hour_avg] * 2080
  ```
- **Net Sales Revenue (NB1 playbooks):**
  ```powerquery
  [Quantity] * [Price] * (1 - [Discount])
  ```
- **SAP Trailing Minus Sign Rescue (`"1,250.00-"` → `-1250`):**
  ```powerquery
  let t = Text.Trim([RawAmt])
  in if Text.End(t, 1) = "-"
     then -Number.FromText(Text.Start(t, Text.Length(t) - 1), "en-US")
     else Number.FromText(t, "en-US")
  ```
- **Arabic Search-Key Normalizer in M (Alef/Ya/Tatweel/Tashkeel, display untouched!):**
  ```powerquery
  let
      t0 = Text.Trim(Text.Clean(Text.Replace([NameAR], Character.FromNumber(160), " "))),
      chars = {
          {Character.FromNumber(1571), Character.FromNumber(1575)}, // Alef Hamza Above -> Alef
          {Character.FromNumber(1573), Character.FromNumber(1575)}, // Alef Hamza Below -> Alef
          {Character.FromNumber(1570), Character.FromNumber(1575)}, // Alef Madda -> Alef
          {Character.FromNumber(1609), Character.FromNumber(1610)}, // Alef Maqsura -> Ya
          {Character.FromNumber(1577), Character.FromNumber(1607)}, // Ta Marbuta -> Ha
          {Character.FromNumber(1600), ""}                          // Tatweel remove
      }
  in
      List.Accumulate(chars, t0, (state, pair) => Text.Replace(state, pair{0}, pair{1}))
  ```
