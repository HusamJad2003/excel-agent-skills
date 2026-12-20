# SaaS Metrics, Trading Comps, Sensitivity Tables & CFO 4-Color Convention

Reference specifications for institutional-grade model styling, SaaS KPI/cohort modeling, comparable company valuation, dynamic sensitivity grids, and final CFO sign-off.

---

## 1. Universal CFO 4-Color Financial Modeling Standard

Apply consistently across EVERY modeling sheet (documented in a mini Legend on `00_Cover_Summary`):

| Element | Font Color | Exact RGB / HEX | Meaning |
| :--- | :--- | :--- | :--- |
| **Hardcoded Inputs** | **Blue** | `#0000FF` (or `#1D4ED8` softened executive blue) | Assumptions, historical typed actuals, scenario toggles |
| **Same-Sheet Formulas** | **Black** | `#000000` (or `#0F172A`) | Calculations referencing cells ONLY on the current tab |
| **Cross-Sheet Links** | **Green** | `#008000` (or `#15803D`) | Formulas pulling from another tab in the **same** workbook |
| **External Workbook Links** | **Red / Maroon** | `#991B1B` (avoid unless strictly unavoidable!) | Links to external `.xlsx` files — document file path & update date |
| **Key Output / Check Highlight** | Soft Fill | `#DCFCE7` (Pass) / `#FEE2E2` (Fail) / `#FEF3C7` (Review) | Balance checks, EV/Share Price, MOIC/IRR banners |

*Font & Alignment Rules:*
- Single clean font (`Arial 9–10pt`, `Calibri 10pt`, or `Segoe UI 9.5pt`). **Zero mixed fonts!**
- Currency header declares scale ONCE in row subtitle: e.g., `USD Millions ($M)` or `SAR Thousands ('000)`. Never put `$` on every row — use `$` on **top row** and **bottom total row** only, accounting format `#,##0;(#,##0);"-"` in between!
- Ratios/multiples: `0.0"x"`, percentages: `0.0%`, shares/EPS: `#,##0.00`.
- Right-align numbers, left-align row labels (mirror to right-align labels on native Arabic `rightToLeft=True` sheets).

---

## 2. SaaS Operating Model & Cohort Metrics

Core subscription tables (`tblCustomers`, `tblMRR_Bridge`):

### 2.1 Monthly MRR Bridge & ARR
```text
  Beginning MRR
+ New Logo MRR            (new customers * avg starter ARPA)
+ Expansion MRR           (upgrades / extra seats)
- Contraction MRR         (downgrades)
- Churned MRR             (canceled accounts)
= Ending MRR              (Check: Beginning + Net New = Ending!)
  Ending ARR              = Ending MRR * 12
```

### 2.2 Institutional SaaS KPI Formulas
```excel
Gross Revenue Retention (GRR) : =IFERROR((BegMRR - Contraction - Churned) / BegMRR, 0)    ' Capped at 100%!
Net Revenue Retention (NRR)   : =IFERROR((BegMRR + Expansion - Contraction - Churned) / BegMRR, 0)  ' Best-in-class > 110–120%
Logo Churn %                  : =IFERROR(ChurnedLogos / BegActiveLogos, 0)
LTV (Gross Margin Adjusted)   : =IFERROR((MonthlyARPA * GrossMarginPct) / MonthlyLogoChurnPct, 0)
CAC                           : =IFERROR(Total_S_and_M_Expense_PrevPeriod / NewLogos_Current, 0)
LTV / CAC                     : =IFERROR(LTV / CAC, 0)                 ' Target >= 3.0x
CAC Payback (Months)          : =IFERROR(CAC / (MonthlyARPA * GrossMarginPct), 0)  ' Target <= 12–18 mo
Magic Number                  : =IFERROR((ARR_t - ARR_{t-1}) / S_and_M_{t-1}, 0)   ' > 0.75–1.0x efficient
Rule of 40                    : =YoY_RevGrowthPct + FCF_MarginPct      ' Target >= 40%
```

### 2.3 Cohort Retention Triangle Formula
Rows = Acquisition Month (`Cohort_M`), Columns = Months Since Signup (`0, 1, 2, ..., 12`).
- Cell value = `=IFERROR(SUMIFS(tblSubs[MRR], tblSubs[Cohort], $A6, tblSubs[AgeMonth], B$5) / $B6, "")` (percentage of Month-0 MRR retained).
- Apply 3-color green-white-amber conditional formatting scale so retention decay curves pop visually!

---

## 3. Trading Comps (Comparable Companies) Table

| Column Group | Exact Formula / Metric |
| :--- | :--- |
| **Market Data** | `Share Price × Diluted Shares (TSM)` = **Market Cap** |
| **EV Bridge** | `EV = Market Cap + Total Debt + Preferred + Minority Interest - Cash` |
| **LTM & NTM Growth** | `(NTM Rev / LTM Rev) - 1` |
| **Profitability** | `EBITDA Margin % = EBITDA / Revenue`, `Net Margin %` |
| **Valuation Multiples** | `EV / Revenue`, `EV / EBITDA`, `EV / EBIT`, `P / E` (`Price / Diluted EPS`) |
| **Summary Block** | `MAX`, `75th %ile` (`PERCENTILE.INC`), `MEDIAN`, `MEAN`, `25th %ile`, `MIN` |
| **Implied Subject Valuation** | Apply Peer **25th / Median / 75th** multiples to Subject Company metric → bridge back from EV to Implied Share Price! |

*Calendarization Guard:* If peers have mixed fiscal year-ends (Dec 31 vs Mar 31 vs Jun 30), calendarize every peer's LTM/NTM Revenue & EBITDA to the same target 12-month window before computing multiples!

---

## 4. Dynamic 1D & 2D Sensitivity Analysis (`Data Table` vs Formula Grid)

### 4.1 Native Excel 2D Data Table (`What-If Analysis`)
- Top-left corner cell (`B4`): **formula link** directly to model output (e.g., `=05_DCF!C32` Implied Share Price).
- Row headers (`C4:G4`): variable 1 steps (e.g., `TGR`: `1.5%, 2.0%, 2.5%, 3.0%, 3.5%`).
- Column headers (`B5:B9`): variable 2 steps (e.g., `WACC`: `8.0%, 8.5%, 9.0%, 9.5%, 10.0%`).
- Select `B4:G9` → **Data → What-If Analysis → Data Table...** → `Row input cell`: `TGR input cell`, `Column input cell`: `WACC input cell`.
- **TRAP:** Both input cells MUST live on the **SAME worksheet** as the Data Table (or Excel throws *"Input cell reference is not valid"*)! If your inputs live on `01_Inputs`, create a local relay cell on `07_Sensitivity` OR use pure closed-form formulas below.

### 4.2 Formula-Based 2D Grid (Zero Volatility — Preferred for LibreOffice / `openpyxl`!)
Native `{=TABLE(...)}` does NOT recalculate reliably in `openpyxl`/partial viewers. Whenever exporting programmatically or for cross-platform sharing, write **explicit formula cells** inside the grid!
```excel
' WACC in $B5 (row), TGR in C$4 (col) — works in Excel, LibreOffice, Google Sheets, AND openpyxl!
=IF(C$4>=$B5,"N/A",
   (PV_UFCF_Fixed + (UFCF_N*(1+C$4)/($B5-C$4)) / (1+$B5)^(N-0.5) - NetDebt) / DilutedShares)
```
*(Highlight the Base Case center cell with bold border + soft green fill `#DCFCE7`!)*

### 4.3 Scenario Toggle (`Base` / `Bull` / `Bear` — Clean, Non-Volatile)
Store 3 columns in `01_Inputs` (`Bear | Base | Bull`), add a Data Validation dropdown `ScenarioSel` (`1`, `2`, or `3` — or text matched via `MATCH`), and pull live row via:
`=INDEX(D12:F12, 1, $C$4)` (NEVER use `OFFSET` or `INDIRECT` for scenario switching — non-volatile `INDEX` keeps recalc fast and trace-precedents working!).

---

## 5. Institutional Model Sign-Off Checklist
1. [ ] **Zero errors:** `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!` scan returns `0`.
2. [ ] **Color discipline:** Every input blue, same-sheet formula black, cross-sheet link green, external link flagged red.
3. [ ] **Formula consistency:** Same formula copied across ALL forecast columns in a row (zero hidden overrides in Year 4!).
4. [ ] **Balance & tie-outs:** `BS Diff = 0.00` in EVERY scenario (`Bear`/`Base`/`Bull`), `Sources = Uses`, `g < WACC`, `ImpliedTGR` reasonable.
5. [ ] **Units & currency:** Every sheet clearly states `$M`/`SAR '000` + fiscal calendar; zero unit drift between schedules.
6. [ ] **Sensitivity sanity:** Increasing WACC lowers valuation; increasing TGR/Exit Multiple raises valuation; Base Case matches DCF output exactly.
7. [ ] **Print readiness:** Every summary & statement tab fits **1 page wide** (`A4` or `Letter` Landscape) with clean headers/footers.
