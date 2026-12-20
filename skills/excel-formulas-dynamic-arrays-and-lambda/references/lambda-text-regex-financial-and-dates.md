# LET, LAMBDA, Text/REGEX, Financial, Date Formulas & Operational Templates

Production copy-ready Excel 365 formulas for reusable functions (`LET`/`LAMBDA`), text parsing (`TEXTSPLIT`/`REGEX*`), corporate finance, dynamic workdates, batch image paths, and classic workbook templates.

---

## 1. `LET` — Readable, Fast Single-Formula Variables

Eliminates duplicate sub-calculations (faster recalc + self-documenting):
```excel
=LET(
    qty, [@Qty],
    price, [@UnitPrice],
    disc, [@Discount],
    gross, qty * price,
    net, gross * (1 - disc),
    tax, net * 0.15,
    ROUND(net + tax, 2)
)
```
- **Guard:** Do not name variables `C`, `R`, `A1`, or existing Excel function names — use descriptive lowercase tokens (`net_rev`, `tax_rate`).
- **Debug Tip:** Temporarily swap the final expression with any intermediate variable name (`net`) to inspect its exact result or array spill.

---

## 2. `LAMBDA` & Array Helper Functions (`BYROW`, `BYCOL`, `MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`)

### 2.1 Reusable Named `LAMBDA` (via `Formulas > Name Manager > New`)
1. Test inline first by appending `(test_args)`:
   ```excel
   =LAMBDA(clean_str, TRIM(CLEAN(SUBSTITUTE(clean_str, CHAR(160), " "))))(A2)
   ```
2. Copy everything **before** `(A2)` into `Name Manager > New`:
   - **Name:** `fxCleanText`
   - **Refers to:** `=LAMBDA(s, TRIM(CLEAN(SUBSTITUTE(s, CHAR(160), " "))))`
   - **Comment:** `Strips NBSP, control chars, and extra spaces.`
3. Call anywhere in the workbook: `=fxCleanText(A2)` or `=fxCleanText(A2:A500)`!

### 2.2 Production `LAMBDA` Library Snippets
- **Arabic Search-Key Normalizer (`fxNormAR`):**
  ```excel
  =LAMBDA(s,
      LET(
          t, TRIM(CLEAN(SUBSTITUTE(s, CHAR(160), " "))),
          a1, SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(t, UNICHAR(1571), UNICHAR(1575)), UNICHAR(1573), UNICHAR(1575)), UNICHAR(1570), UNICHAR(1575)),
          a2, SUBSTITUTE(SUBSTITUTE(a1, UNICHAR(1600), ""), UNICHAR(1609), UNICHAR(1610)),
          SUBSTITUTE(a2, UNICHAR(1577), UNICHAR(1607))
      )
  )
  ```
  *(Codepoints: `1571`=أ, `1573`=إ, `1570`=آ, `1575`=ا, `1600`=Tatweel `ـ`, `1609`=ى, `1610`=ي, `1577`=ة, `1607`=ه. Pure ASCII formula — zero encoding corruption!)*

- **Safe Percent Change (`fxPctChange`):**
  ```excel
  =LAMBDA(curr, prev, IF(OR(prev=0, ISBLANK(prev)), IF(curr=0, 0, NA()), (curr - prev) / ABS(prev)))
  ```

- **Row-Wise Totals / Dynamic KPI Flag (`BYROW`):**
  ```excel
  =BYROW(C2:N20, LAMBDA(r, IF(COUNTIF(r, "<0")>0, "Deficit Month", "OK")))
  ```

- **Column-Wise Max (`BYCOL`):**
  ```excel
  =BYCOL(C2:N20, LAMBDA(c, MAX(c)))
  ```

- **Running Cumulative Balance (`SCAN`):**
  ```excel
  =SCAN(0, tblLedger[NetAmount], LAMBDA(acc, x, acc + x))
  ```

- **Fold Array Into Single String / Nested Replace (`REDUCE`):**
  ```excel
  =REDUCE(A2, tblStopWords[Word], LAMBDA(txt, w, SUBSTITUTE(txt, w, "")))
  ```

- **Element-Wise Transform Across Two Tables (`MAP`):**
  ```excel
  =MAP(tblPlan[Qty], tblActual[Qty], LAMBDA(p, a, IF(p=0, 0, (a - p) / p)))
  ```

- **Dynamic Multiplication / Grid Matrix (`MAKEARRAY`):**
  ```excel
  =MAKEARRAY(5, 4, LAMBDA(r, c, "R" & r & "-C" & c))
  ```

> **Note:** Prefix unused parameters or guard inputs with `ISOMITTED(opt_arg)` inside optional-argument `LAMBDA`s:
> `=LAMBDA(amt, [tax], amt * (1 + IF(ISOMITTED(tax), 0.15, tax)))`

---

## 3. Text Parsing & `REGEX*` (Excel 365)

### 3.1 Modern Text Functions
| Function | Recipe | Result |
| :--- | :--- | :--- |
| `TEXTSPLIT` | `=TEXTSPLIT(A2, " - ")` | Splits across columns |
| `TEXTSPLIT` (to rows) | `=TEXTSPLIT(A2, , ", ")` | Splits comma list downward |
| `TEXTJOIN` | `=TEXTJOIN(", ", TRUE, UNIQUE(FILTER(tblItems[Tag], tblItems[ID]=E2)))` | Joins ignoring blanks (`TRUE`) |
| `TEXTBEFORE` / `TEXTAFTER` | `=TEXTBEFORE(A2, "@")` / `=TEXTAFTER(A2, "-", -1)` | `-1` grabs text after **last** delimiter |
| `UPPER` / `LOWER` / `PROPER` | `=UPPER(A2)` -> Paste Values `Ctrl+V, V` | Header standardization (`IDEA-0004`) |
| `VALUETOTEXT` | `=VALUETOTEXT(A2:A5, 0)` | Clean debug stringification |
| Batch Image Path (`IDEA-0169`) | `=PathCell & NameCell & ".png"` (trailing `\` in `PathCell`) OR `=PathCell & "\" & NameCell & ".png"` | Bulk employee photo path (`&` via `Shift+7`) |

### 3.2 Excel 365 Native `REGEX*` Functions (PCRE2 Syntax)
Check Excel 365 channel availability before distributing to older Excel clients (`_xlfn.REGEXTEST` fallback if absent):
- **Validate Email (`REGEXTEST`):**
  ```excel
  =REGEXTEST(A2, "^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")
  ```
- **Extract First Invoice Code (`REGEXEXTRACT`):**
  ```excel
  =REGEXEXTRACT(A2, "INV-\d{4}-\d+")
  ```
- **Extract ALL Numbers (`return_mode = 1`):**
  ```excel
  =REGEXEXTRACT(A2, "\d+(?:\.\d+)?", 1)
  ```
- **Strip Extra Symbols / Normalize Phone (`REGEXREPLACE`):**
  ```excel
  =REGEXREPLACE(A2, "[^\d+]", "")
  ```
- **Extract Arabic-only tokens (`[\u0600-\u06FF]+`):**
  ```excel
  =REGEXEXTRACT(A2, "[\x{0600}-\x{06FF}]+", 1)
  ```

---

## 4. Corporate & Personal Finance Formulas

| Task | Excel Formula | Sign Convention / Guard |
| :--- | :--- | :--- |
| Monthly Loan Payment | `=-PMT(AnnualRate/12, Years*12, Principal)` | Negate or set `pv` negative so payment reads positive |
| Interest / Principal Portion | `=-IPMT(r/12, Period, n*12, P)` / `=-PPMT(r/12, Period, n*12, P)` | `IPMT + PPMT = PMT` exact check |
| Future Value (Savings) | `=-FV(r/12, n*12, MonthlyDeposit, InitialBal, 0)` | `type=0` end of month; `1` start of month |
| Present Value | `=-PV(r/12, n*12, Payment)` | Discount rate period must match payment period |
| Effective Annual Rate | `=EFFECT(NominalRate, 12)` | Converts nominal monthly APR to true APY |
| Net Present Value (Equal Periods) | `=NPV(DiscountRate, C3:C7) + C2` | **Critical:** Exclude Year-0 outflow `C2` from `NPV(...)`! |
| Dated NPV (Irregular Cash Flows) | `=XNPV(DiscountRate, CashFlows, Dates)` | First date = Year-0 investment (handles exact day counts) |
| Internal Rate of Return | `=IRR(C2:C7, 0.1)` | Supply `0.1` guess if cash flows flip sign twice |
| Dated IRR (Industry Standard) | `=XIRR(CashFlows, Dates, 0.1)` | Needs >=1 negative and >=1 positive cash flow |
| Depreciation (Straight-Line) | `=SLN(Cost, Salvage, LifeYears)` | Fixed annual depreciation |
| VAT Net / Gross (e.g., 15%) | Net: `=ROUND(Gross/1.15, 2)` · VAT: `=Gross-ROUND(Gross/1.15, 2)` | Guarantees `Net + VAT = Gross` to the cent/halala |

---

## 5. Dynamic Dates & Workday Calculations

| Goal | Excel Formula | Notes |
| :--- | :--- | :--- |
| Working days (Sat–Thu / Fri–Sat Gulf weekend!) | `=NETWORKDAYS.INTL(StartDate, EndDate, 7, tblHolidays[Date])` | Code **`7`** = Fri–Sat weekend; **`1`** = Sat–Sun; `"0000110"` custom mask (Mon..Sun) |
| Working days (Standard Mon–Fri) | `=NETWORKDAYS(StartDate, EndDate, tblHolidays[Date])` | Inclusive of both Start & End dates |
| Add N business days (Gulf Fri–Sat) | `=WORKDAY.INTL(StartDate, 10, 7, tblHolidays[Date])` | SLA / delivery due date |
| First day of month | `=EOMONTH(A2, -1) + 1` | Safer than `DATE(YEAR(A2), MONTH(A2), 1)` for spill arrays |
| Last day of month / quarter | `=EOMONTH(A2, 0)` / `=EOMONTH(A2, 3 - MOD(MONTH(A2)-1, 3) - 1)` | Exact leap-year handling |
| N months forward/backward | `=EDATE(A2, 6)` | Contract renewal / warranty expiry |
| Exact Age / Tenure (`Y, M, D`) | `=DATEDIF(StartDate, TODAY(), "Y") & "y " & DATEDIF(StartDate, TODAY(), "YM") & "m"` | Keep `TODAY()` out of static audit snapshots (stamp date instead) |
| Quarter Label (`2026-Q1`) | `=YEAR(A2) & "-Q" & ROUNDUP(MONTH(A2)/3, 0)` | Clean pivot/chart grouping label |
| ISO Week Number | `=ISOWEEKNUM(A2)` | Standard Monday-start week numbering |
| Days Remaining (countdown) | `=MAX(0, DueDate - TODAY())` | Avoids misleading negative remaining counts |

---

## 6. Core Statistical & Operational Sheet Templates (Preserved Prior Craft)

### 6.1 Core Functions Quick Table
`SUM` · `AVERAGE` · `COUNT` (numeric only) · `COUNTA` (non-empty) · `COUNTIF` · `SUMIF` · `MIN` · `MAX` · `IF` · `RANK` / `RANK.EQ` · `PRODUCT` · `VLOOKUP` · `INDEX/MATCH` · `UPPER` · `DGET`.

### 6.2 Stock Control / Inventory Management Sheet (*Brain Behind Business*)
Columns: `Product` | `Unit Price` | `Qty in Hand` | `Qty Sold` | `Inventory Value` | `Sales Value` | `Available Stock` | `Status`
- `Inventory Value`: `=[@[Unit Price]] * [@[Qty in Hand]]`
- `Sales Value`: `=[@[Unit Price]] * [@[Qty Sold]]`
- `Available Stock`: `=[@[Qty in Hand]] - [@[Qty Sold]]`
- `Status`: `=IF([@[Available Stock]]<=20, "Reorder", "Available")` (Arabic UI: `"إعادة طلب"` / `"متوفر"`)
- Red Alert: `Conditional Formatting > New Rule > Format only cells that contain > Specific Text > Reorder` -> Red Fill.

### 6.3 Student Grades, Pass/Fail & Ranking (*Excel With Me — ممدوح صلاح الدين*)
- `Total`: `=SUM(C2:G2)`
- `Average`: `=AVERAGE(C2:G2)`
- `Result`: `=IF(I2>=50, "Pass", "Fail")` (Arabic: `=IF(I2>=50, "ناجح", "راسب")` paired with `Text that Contains` green/red Conditional Formatting!)
- `Class Rank`: `=RANK.EQ(H2, $H$2:$H$50, 0)` (`0` = descending; use `RANK` only for legacy 2007 compatibility).

### 6.4 Transparent Source-Coverage Note
- Preserved from `excel-formulas-cleaning-and-tables`: `IDEA-0053`, `IDEA-0147` (`DGET`), and catalog items (*اهم المعادلات الاحصائية*, *كشف حضور و غياب*, *تحليل نتائج الطلاب*, *تثبيت الخلايا*) had summary-only/`[NO_TECHNICAL_STEPS]` status in original NotebookLM exports. All extended `LAMBDA`, `REGEX*`, `GROUPBY`/`PIVOTBY`, financial, and date formulas above follow official Microsoft 365 Excel specifications.
