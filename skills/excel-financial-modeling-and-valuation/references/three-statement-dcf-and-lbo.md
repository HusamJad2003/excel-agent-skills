# 3-Statement Integration, DCF Valuation, WACC & LBO Debt Sweep

Institutional modeling blueprint aligned with Wall Street CFO, `anthropics/financial-services`, and `iOfficeAI/OfficeCLI` modeling standards — adapted for global currency, tax, and Sharia-compatible financing requirements.

---

## 1. Tab Architecture (Left-to-Right Flow)

| Tab | Role | Contains |
| :--- | :--- | :--- |
| `00_Cover_Summary` | Executive Output | Valuation football field / summary KPIs, scenario toggle (`Base/Bull/Bear`), `ALL CHECKS OK` pill |
| `01_Inputs` | Single Source of Truth | All blue-font drivers (`Rev Growth`, `EBITDA Margin`, `Tax Rate`, `DSO/DIO/DPO`, `CapEx %`, `WACC`, `TGR`, `Exit Multiple`, `Circ_Switch`) |
| `02_Revenue_COGS` | Operating Schedule | Volume × Price or segment buildup, unit economics, gross margin bridge |
| `03_WC_PPnE_Debt` | Supporting Schedules | Working capital rollforward, PP&E + depreciation waterfall, Debt & Interest / Cash sweep schedule |
| `04_3Stmt` | Integrated Financials | Historical (3Y) + Forecast (5Y) Income Statement, Balance Sheet, Cash Flow Statement + `BS Check` row |
| `05_DCF` | Intrinsic Valuation | UFCF bridge, WACC build, mid-year discounting, Terminal Value (GGM + Exit Multiple), EV → Equity Bridge |
| `06_LBO` | Sponsor Buyout Model | Sources & Uses, Entry/Exit valuation, Debt Tranche Waterfall, Cash Sweep, MOIC & `IRR`/`XIRR` |
| `07_Sensitivity` | Scenarios & Data Tables | 2D WACC × TGR / Exit Multiple grids, Scenario Manager (`CHOOSE`/`INDEX` driven — avoid volatile offsets!) |
| `08_Checks` | Central Audit Dashboard | Links every Balance Sheet, Cash tie, Sources=Uses, and `g < WACC` check into one `PASS`/`FAIL` banner |

---

## 2. Integrated 3-Statement Model Linkages (`04_3Stmt`)

**Rule:** Never plug Cash to force a Balance Sheet balance! Balance occurs naturally when **every non-cash BS delta appears exactly once on the Cash Flow Statement**.

| Schedule / Line | Formula Link | Balance Sheet Effect |
| :--- | :--- | :--- |
| **Net Income** | Bottom of IS | `+ Retained Earnings` (BS Equity) and top of Operating CF |
| **Depreciation & Amort.** | From PP&E Schedule (`Gross PP&E` / Useful Life) | Reduces Net PP&E on BS; added back in Operating CF |
| **Accounts Receivable (AR)** | `=Revenue * (DSO / DaysInYear)` | `- ΔAR` in Operating CF (`-(AR_t - AR_{t-1})`) |
| **Inventory** | `=COGS * (DIO / DaysInYear)` | `- ΔInv` in Operating CF |
| **Accounts Payable (AP)** | `=COGS * (DPO / DaysInYear)` | `+ ΔAP` in Operating CF |
| **CapEx** | `=Revenue * CapExPct` (or unit schedule) | Increases Gross PP&E; negative `-CapEx` in Investing CF |
| **Mandatory Debt Repay.** | From Debt Schedule | Reduces Debt on BS; negative in Financing CF |
| **Optional Cash Sweep** | `=MIN(BeginDebt - MandRepay, MAX(0, CashBeforeSweep - MinCash))` | Reduces Debt & Cash equally |
| **Ending Cash** | `=BeginCash + OCF + ICF + FCF` | Links directly to BS Cash line! |

**Mandatory Period Check Row (Repeat in EVERY Forecast Column `t`):**
```excel
BS_Check_t : =ROUND(TotalAssets_t - (TotalLiabilities_t + TotalEquity_t), 2)
MasterGate : =IF(MAX(ABS(BS_Check_Range)) < 0.01, "ALL BALANCED", "ERROR: BS OFF")
```

### Circular-Reference Toggle (`Circ_Switch`) for Average Interest / Revolver
Interest on **average debt balance** (`(BeginDebt + EndDebt) / 2`) creates an intentional circular loop between Interest Expense → Net Income → Cash Flow → Revolver Draw → EndDebt.

1. Place a named blue input cell **`Circ_Switch`** on `01_Inputs` (`1` = Average Balance [Iterative Calc ON], `0` = Beginning Balance [Zero Circularity!]).
2. Enable **File → Options → Formulas → Enable iterative calculation** (`Max Iterations = 100`, `Max Change = 0.001`).
3. Wrap interest expense safely:
   ```excel
   InterestExp_t : =IF(Circ_Switch=1,
                      AVERAGE(BeginDebt_t, EndDebt_t) * DebtRate_t,
                      BeginDebt_t * DebtRate_t)
   ```
   *(If a `#VALUE!` or `#DIV/0!` ever corrupts iterative state: set `Circ_Switch = 0`, press `F9` to flush the loop, fix the bug, then flip `Circ_Switch = 1`!)*

---

## 3. Discounted Cash Flow (DCF) & WACC Build (`05_DCF`)

### 3.1 Unlevered Free Cash Flow (UFCF)
```text
  EBIT (Operating Income)
- Taxes on EBIT  (EBIT * EffectiveTaxRate)      = NOPAT
+ Depreciation & Amortization (non-cash)
- Capital Expenditures (CapEx)
- Change in Net Working Capital (ΔNWC = NWC_t - NWC_{t-1}, excl. Cash & Debt)
= Unlevered Free Cash Flow (UFCF)
```
*(Consistency Guard: UFCF excludes interest and uses **WACC**. If modeling **Levered** Free Cash Flow, discount at **Cost of Equity `Ke`** instead — NEVER mix!)*

### 3.2 WACC (Weighted Average Cost of Capital)
```excel
CostOfEquity (Ke)  : =Rf + Beta_Relevered * ERP + CountryRiskPrem + SizePrem
AfterTaxDebt (Kd)  : =PreTaxDebtCost * (1 - TaxRate)
TotalCap (V)       : =MarketCap_E + TotalDebt_D + Preferred_P
WACC               : =(E/V)*Ke + (D/V)*Kd + (P/V)*Kp
```
- Use **market values** (not book values!) for `E` and `D` weights whenever available.
- Re-lever Hamada Beta when using peers: `Beta_L = Beta_U * (1 + (1 - Tax) * (D/E))`.
- Watch currency/inflation parity: USD nominal cash flows require USD nominal WACC; SAR/AED pegged currencies require matching sovereign yield + ERP.

### 3.3 Mid-Year Discounting & Terminal Value (Both Methods Required!)
```excel
' Period index t = 1..5; mid-year factor = t - 0.5 (except terminal exit multiple uses end-of-year N!)
PV_UFCF_t        : =UFCF_t / (1 + WACC)^(t - 0.5)

' Method A: Gordon Growth Model (Perpetuity) — HARD GUARD: TGR < WACC!
TV_GGM           : =IF(TGR >= WACC, "ERR: g>=WACC", UFCF_N * (1 + TGR) / (WACC - TGR))
PV_TV_GGM        : =TV_GGM / (1 + WACC)^(N - 0.5)   ' mid-year convention for ongoing perpetual flow
ImpliedExitMult  : =IFERROR(TV_GGM / EBITDA_N, 0)     ' sanity check vs peers!

' Method B: Exit Multiple Method (EV/EBITDA)
TV_Mult          : =EBITDA_N * ExitMultiple
PV_TV_Mult       : =TV_Mult / (1 + WACC)^N            ' end-of-year sale assumption!
ImpliedTGR       : =IFERROR((TV_Mult*WACC - UFCF_N) / (TV_Mult + UFCF_N), 0)  ' sanity check!
```
**Always cross-check both methods!** If `ImpliedTGR > Long-Run GDP Growth` (e.g., `> 3–4%` developed, `> 4–5%` emerging), Exit Multiple is aggressive.

### 3.4 Enterprise Value (EV) to Implied Share Price Bridge
```text
  Enterprise Value (EV)  = SUM(PV_UFCF_1..N) + PV_TerminalValue
- Total Debt (incl. Finance Leases)
- Preferred Stock & Minority Interest (Non-Controlling Interest)
+ Cash & Cash Equivalents (excess cash)
= Implied Equity Value
/ Diluted Shares Outstanding (incl. TSM options)
= Implied Share Price  (compare % upside/downside vs Current Price!)
```

---

## 4. LBO (Leveraged Buyout) Model Core (`06_LBO`)

### 4.1 Sources & Uses (Hard Balance Gate: `Total Sources = Total Uses`)
- **Uses:** Purchase Equity Value + Refinance Existing Debt + Transaction Fees + Financing Fees (amortized, non-cash!) + Minimum Cash to BS.
- **Sources:** Senior Secured Term Loan (`TLA`/`TLB`, e.g., `3.0–4.0× EBITDA`) + Subordinated / Mezzanine Debt (`1.0–1.5×`) + Rollover Equity + **Sponsor Equity** (plug: `Total Uses - All Other Sources`).
- **Check:** `=IF(ROUND(SUM(Sources)-SUM(Uses),2)=0,"BALANCED","DIFF")`

### 4.2 Debt Tranche Waterfall & Cash Sweep
1. Compute **Cash Available for Debt Service (CADS)** = `EBITDA - CashTaxes - CapEx - ΔNWC - CashInterest`.
2. Pay **Mandatory Amortization** strictly in seniority order (`Revolver → Term Loan A → Term Loan B → Mezzanine`).
3. Apply **Optional Cash Sweep** (`=MIN(RemainingBalance, MAX(0, CADS_AfterMand))`) to prepayable tranches (note: non-call/prepayment penalties on bonds/mezzanine).
4. **Exit & Returns:**
   ```excel
   ExitEV      : =ExitEBITDA * ExitMultiple
   ExitEquity  : =ExitEV - EndingTotalDebt + EndingCash
   MOIC        : =IFERROR(ExitEquity / SponsorEquity, 0)
   IRR (annual): =IFERROR((ExitEquity / SponsorEquity)^(1/HoldYears) - 1, 0)
   XIRR (dated): =XIRR(EquityCF_Range, Date_Range)   ' negative at entry, positive at exit/dividends!
   ```
   *(Check credit covenants across every year: `Total Leverage = Debt / EBITDA`, `Interest Coverage = EBITDA / CashInterest`, `DSCR = (EBITDA - CapEx) / TotalDebtService`.)*

---

## 5. Sharia-Compatible (Zero-Interest / Islamic Finance) Adaptation Note
When modeling GCC/Islamic-finance entities (`Murabaha`, `Ijara`, `Sukuk`, `Musharakah`):
- Replace interest-bearing `Revolver`/`Term Loan` labels with **Profit-Bearing Financing Facilities** (`Murabaha Facility`, `Ijara Lease Liability`, `Sukuk`).
- Compute **Profit Rate / Rental Markup** on remaining principal (avoid compounding late-payment penalty interest into revenue!).
- Check standard AAOIFI financial screening ratios where requested: `Debt / Market Cap < 30%`, `Interest-Bearing Cash+Deposits / Market Cap < 30%`, `Non-Compliant Income / Total Revenue < 5%`.
- In DCF, substitute the **unlevered equity/asset discount rate (or Islamic hurdle rate)** labeled transparently as `Expected Cost of Capital / Hurdle Rate` instead of claiming tax-deductible conventional `Riba` interest shields where legally inapplicable.

---

## 7. FAST Standard & ICAEW-Compliant Financial Modeling Rules (`v1.6`)

Officially recognized by **ICAEW** as compliant with its *Twenty Principles* — [`fast-standard.org`](https://www.fast-standard.org/):

| Pillar | Concrete Rule in Every Model | Anti-Pattern Banned |
| :--- | :--- | :--- |
| **F — Flexible** | Single `Assumptions / Inputs` block + scenario selector (`Bear / Base / Bull`) drives all 3 statements & DCF dynamically | Copying entire workbook tabs per scenario |
| **A — Appropriate** | Simplest readable formula wins (`SUMIFS`, `INDEX/MATCH`, corkscrew roll-forwards) | Clever 6-line nested formulas nobody can audit |
| **S — Structured** | Strict layer tabs: `Cover` → `Control/Checks` → `Inputs` → `Calcs/Schedules` → `Outputs (3-Stmt/DCF)` → **single shared left-to-right timeline** (e.g., Col `J` = FY2026 across EVERY sheet!) | Misaligned column years across tabs |
| **T — Transparent** | Break complex logic into **Ingredient Rows** above the calculation row (`<= 1–2` ops/cell), **zero buried hardcodes**, corkscrews (`Opening + Additions - Reductions = Closing`) | Embedding `*1.15` or `+50000` inside formulas |

- **Circularity Switch Guard:** Never leave Excel Iterative Calculation blindly ON — build an explicit binary `Circ_Breaker` toggle (`1 = Active, 0 = Break`) inside `Control`, using Beginning-of-Period Debt interest (`=BoP_Debt * Rate`) whenever possible for zero circularity!
- **Sign Convention Banner:** State clearly in row `4` of every schedule (`Positive = Cash Inflow / Asset; Negative = Outflow / Expense` OR `(Expenses shown positive, subtracted explicitly)` — pick ONE and never mix!).
