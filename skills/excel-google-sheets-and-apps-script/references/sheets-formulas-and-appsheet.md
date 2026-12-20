# Google Sheets Power Formulas, AppSheet, Arabic RTL & Excel Parity

Complete reference distilled from **1,358 Google Sheets videos** (`EXCEL_AND_GSHEETS_FULL_ANALYSIS.md`: `459` Arabic + `899` English), including Excel ↔ Google Sheets migration traps.

---

## 1. `QUERY()` — SQL-Like Reporting Engine

Syntax: `=QUERY(data, query_string, [headers])`

### Clause Order (STRICT — Out-of-Order Throws `#VALUE!`)
`SELECT` → `WHERE` → `GROUP BY` → `PIVOT` → `ORDER BY` → `LIMIT` → `OFFSET` → `LABEL` → `FORMAT`

```excel
' Classic range reference uses column LETTERS (A, B, C)
=QUERY(Orders!A1:G5000,
  "SELECT C, SUM(F), COUNT(A)
   WHERE B = 'Paid' AND A >= date '"&TEXT(B2,"yyyy-mm-dd")&"'
   GROUP BY C
   ORDER BY SUM(F) DESC
   LIMIT 10
   LABEL C 'Region', SUM(F) 'Revenue', COUNT(A) 'Orders'
   FORMAT SUM(F) '#,##0.00'", 1)

' Dynamic pivot summary
=QUERY(Orders!A1:G, "SELECT C, SUM(F) WHERE C IS NOT NULL GROUP BY C PIVOT D", 1)

' Computed array {stack} or IMPORTRANGE() MUST use Col1, Col2, Col3 (NOT A, B, C!)
=QUERY({North!A2:F; South!A2:F},
  "SELECT Col3, SUM(Col6) WHERE Col3 IS NOT NULL GROUP BY Col3 ORDER BY SUM(Col6) DESC", 0)
```

### Top 4 `QUERY()` Traps
1. **Mixed-type column trap:** `QUERY` infers ONE data type per column by majority vote. Numeric IDs mixed with text SKUs silently drop the minority type as blank! Fix: format ID columns as Plain Text or wrap `ARRAYFORMULA(TO_TEXT(A1:F))` before querying.
2. **Date filter format:** Always use ISO literal `date 'yyyy-mm-dd'` (`"WHERE A >= date '" & TEXT(B2,"yyyy-mm-dd") & "'"`).
3. **Header row miscount:** Always pass explicit `headers` (`1` or `0`), never rely on auto-detect (`-1`).
4. **Hardcoded column letters:** Shifting/inserting a column breaks `"SELECT C"` silently — prefer `Col` indexing or `MATCH`-driven column helper (`"Col" & MATCH("Revenue", A1:Z1, 0)`).

---

## 2. `IMPORTRANGE()` — Cross-Workbook Hub & Spoke

Syntax: `=IMPORTRANGE("spreadsheet_url_or_id", "SheetName!A1:F1000")`

- **One-time authorization:** First execution shows `#REF!` ("Allow access"). Click once manually per source→target pair.
- **Stack multiple regional/branch files vertically** (semicolon `;` stacks rows in US locale; comma `,` stacks columns; use `\` in EU/semicolon locales!):
  ```excel
  =LET(
    s1, IMPORTRANGE(Settings!B2,"Sales!A2:G"),
    s2, IMPORTRANGE(Settings!B3,"Sales!A2:G"),
    QUERY({s1; s2}, "SELECT * WHERE Col1 IS NOT NULL", 0)
  )
  ```
- **Performance guard:** Avoid chaining `IMPORTRANGE` → `IMPORTRANGE` → `IMPORTRANGE` (causes lag/timeouts). Import once into a hidden `_RawImport` tab, then run `QUERY`/`SUMIFS`/charts against `_RawImport` locally.
- **Closed-range discipline:** Use `"Sales!A1:G5000"` instead of `"Sales!A:Z"` when possible to reduce cell transfer load and speed up refresh.

---

## 3. `ARRAYFORMULA()`, `MAP()`, `BYROW()` & Open Ranges

Fill an entire column from row 1 with **one formula** (no drag-down, auto-expands for Google Forms / AppSheet / n8n rows!):

```excel
' Self-contained header + row calculation (placed in Row 1!)
=ARRAYFORMULA(
  IF(ROW(A:A)=1, "Line Total",
    IF(A:A="", "", ROUND(C:C * D:D * (1 + E:E), 2))
  )
)

' IMPORTANT: AND()/OR()/SUM() collapse entire array to 1 scalar! Use * (AND) and + (OR):
=ARRAYFORMULA(IF(ROW(A:A)=1, "Status",
  IF(A:A="", "", IF((C:C>0)*(D:D<=E:E), "REORDER", "OK"))))

' Running Total or Row-wise Aggregation (where ARRAYFORMULA fails):
=BYROW(B2:E, LAMBDA(r, IF(COUNTA(r)=0, "", SUM(r))))

' Lookup entire column cleanly (with fallback):
=ARRAYFORMULA(IF(A2:A="","", IFNA(XLOOKUP(A2:A, Items!A:A, Items!B:B), "UNKNOWN_SKU")))
```
*Warning:* Never type manually inside the spill column below an `ARRAYFORMULA` — throws `#REF! Array result was not expanded`.

---

## 4. `GOOGLEFINANCE()`, `GOOGLETRANSLATE()` & `SPARKLINE()`

```excel
' Live price (delayed up to 20 min) & 30-day history
=GOOGLEFINANCE("NASDAQ:GOOGL", "price")
=GOOGLEFINANCE("CURRENCY:USDSAR")
=GOOGLEFINANCE("CURRENCY:USDEUR", "price", TODAY()-30, TODAY(), "DAILY")

' Translation + language detection (cache via Paste Values for large catalogs to avoid quota throttling!)
=DETECTLANGUAGE(A2)
=GOOGLETRANSLATE(A2, "en", "ar")
=IF(A2="","", GOOGLETRANSLATE(A2, "auto", "en"))

' Inline SPARKLINE (bar, column, line, winloss)
=SPARKLINE(B2:M2, {"charttype","column";"color","#185C37";"highcolor","#0EA5E9";"lowcolor","#DC2626"})
=SPARKLINE(C2, {"charttype","bar";"max",1;"color1",IF(C2>=0.8,"#16A34A",IF(C2>=0.5,"#D97706","#DC2626"))})
=SPARKLINE(GOOGLEFINANCE("CURRENCY:USDSAR","price",TODAY()-30,TODAY()), {"charttype","line";"linewidth",2;"color","#0F172A"})
```
*(Notice: inside `{...}` literal arrays, `;` starts a new row and `,` separates columns in **US locale**, whereas **semicolon locales** use `;` for columns and `\` for rows — huge migration trap!)*

---

## 5. `AppSheet` — No-Code Mobile App on Top of Google Sheets

Pattern highlighted in *Excel For Freelancers* (`Mobile Inventory Manager App`):
1. Put each entity on its own clean Sheet tab (`Items`, `StockMoves`, `Customers`, `Orders`), Row 1 = clean snake_case/English headers, zero merged cells, zero formulas inside raw table headers.
2. Include a unique Key column (`_ID`, filled by AppSheet `UNIQUEID()`), plus `CreatedAt`, `UpdatedBy`, `Photo` (stores Drive relative image path!).
3. Open **Extensions → AppSheet → Create an app**.
4. Configure Column Types (`Ref` for foreign keys `SKU → Items`, `Enum` for statuses, `Price`/`Decimal`, `DateTime`, `Image`, `Scan` toggle ON for mobile camera barcode scanning!).
5. Compute `OnHand` as a **Virtual Column** or Sheet formula (`SUM(SELECT(StockMoves[QtyIn],...))`), and enable **Slices** + **Bots** for low-stock push/email alerts.

---

## 6. Arabic RTL & `LOCALE` Rules in Google Sheets

- **Right-to-Left sheet direction:** Click **Format → Sheet direction → Right-to-left** (or via Apps Script: `sheet.setRightToLeft(true)`).
- **RTL Column alignment:** Align Arabic text right (`RIGHT`), codes/SKUs center, currency/KPI numbers `LEFT` or `RIGHT` consistently with tabular formatting.
- **Font selection:** `Cairo`, `Tajawal`, `IBM Plex Sans Arabic`, or `Noto Sans Arabic` (built into Google Fonts inside Sheets — unlike Excel desktop!).
- **Locale check (`File → Settings → Locale`):**
  - **United States / UK:** Decimal `.`, argument separator `,`, array column `,` / row `;`.
  - **France / Germany / Spain / many Arab locales (Egypt/Morocco/Algeria):** Decimal `,`, argument separator `;` — formulas break if you paste raw US commas or `SPARKLINE` literal syntax! Always confirm Locale before deploying templates.
  - **Egypt/Gulf date note:** Prefer ISO `yyyy-mm-dd` or explicit `DATE(2026,12,20)` inside formulas to avoid `DD/MM` vs `MM/DD` flips.

---

## 7. Excel ↔ Google Sheets Formula Parity & Migration Traps

| Feature / Formula | Microsoft Excel 365 | Google Sheets | Migration Action |
| :--- | :--- | :--- | :--- |
| SQL-style aggregation | `GROUPBY` / `PIVOTBY` / Power Query | `QUERY()` | Translate to `GROUPBY` or Power Query when moving Sheets → Excel |
| Cross-file live link | Power Query / external ref (breaks offline) | `IMPORTRANGE()` | Replace with Power Query folder/web connector in Excel |
| Live FX / stocks | `STOCKHISTORY` / Data Types (M365) | `GOOGLEFINANCE()` | Swap connector when migrating |
| Auto-fill whole column | Table Calculated Columns / dynamic spill | `ARRAYFORMULA()` | Convert to Excel `Ctrl+T` Table calculated column |
| `VSTACK` / `HSTACK` | Native | Native (`{a;b}` / `VSTACK` / `HSTACK`) | Full parity |
| `XLOOKUP` / `FILTER` / `UNIQUE` / `SORT` / `LET` / `LAMBDA` | Native | Native | Full parity (watch `BYROW` return shape!) |
| Inline charts | Sparklines (Ribbon Insert) | `SPARKLINE()` formula | Formula turns `#NAME?` in Excel — rebuild via Ribbon |
| `REGEXMATCH`/`EXTRACT`/`REPLACE` | `REGEXTEST`/`REGEXEXTRACT`/`REGEXREPLACE` (365) | `REGEXMATCH`/`REGEXEXTRACT`/`REGEXREPLACE` | Rename `REGEXMATCH` ↔ `REGEXTEST` |
| Data Model / Power Pivot / DAX | Native (`>1M` rows) | Not supported (`10M` cells hard cap total!) | Export BigQuery/Looker Studio or stay in Excel/Power BI |
| Automation Language | VBA `.xlsm` + Office Scripts (TS) | Google Apps Script (JS) | Must rewrite (zero automatic conversion!) |
| Checkbox cells | M365 Insert Checkbox (`TRUE`/`FALSE`) | Native Checkbox | Full parity (older Excel drops checkbox to text!) |

---

## 8. Grounded Video Sources
- *Kevin Stratvert* — [Google Sheets Tutorial for Beginners](https://www.youtube.com/watch?v=TENAbUa-R-w) (1.8M views)
- *freeCodeCamp.org* — [Google Sheets - Full Course](https://www.youtube.com/watch?v=N2opj8XzYBY) (2.2M views)
- *Leila Gharani* — [Google Sheets vs Excel: 10 Features Sheets Did First](https://www.youtube.com/watch?v=n2DxXffRxBM) (546K views)
- *Analytics with Adam* — [Google Sheets Query Function Explained in 3 minutes!](https://www.youtube.com/watch?v=fii9WQ6NPs0) · [How to Sync Excel with Google Sheets Using Power Query](https://www.youtube.com/watch?v=Epv5AX69JIU)
- *Chester Tugwell* — [Google Sheets IMPORTRANGE](https://www.youtube.com/watch?v=35TDZxODw2k) · [GOOGLEFINANCE Live Stocks Tracker](https://www.youtube.com/watch?v=GpXAJF9Fx4Q)
- *ElSearshgy - السيرشجى* — [شرح دالة Importrange](https://www.youtube.com/watch?v=xrwb9mKefhI) · [كيفية ملء عمود تلقائياً باستخدام ARRAYFORMULA](https://www.youtube.com/watch?v=dJ4SJR7ZprU)
- *eLearn School* — [IMPORTRANGE + QUERY استيراد وتجميع البيانات](https://www.youtube.com/watch?v=AABd9EyQ_LE)
- *excelisfun* — [SPLIT, JOIN and ARRAYFORMULA in Google Sheets](https://www.youtube.com/watch?v=o9B6HCFv0x0)
- *Excel For Freelancers* — [Mobile Inventory Manager App And Sync With Excel And AppSheet](https://www.youtube.com/watch?v=t4PvToFc1OU)
- *Nology - نولوجي* — [Google Sheets دليلك لتعلم جوجل شيت](https://www.youtube.com/watch?v=urlG0Hr4frk) (605K views)
