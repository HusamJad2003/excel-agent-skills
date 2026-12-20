# VAT & E-Invoicing, AR/AP Aging, Bank Reconciliation, Fixed Assets & EOSB Accruals

Companion technical runbook for `excel-corporate-accounting-and-gl` covering statutory tax readiness (**ZATCA / ETA / EU VAT**), subledger aging, bank matching, depreciation (`SLN`/`DDB`/`SYD`), and payroll + **End-of-Service Benefit (`EOSB`)** accruals.

---

## 1. VAT / Tax Return & E-Invoicing Readiness (ZATCA / ETA / EU VAT)

### 1.1 Tax Code Master (`tblTax`)
`TaxCode | Jurisdiction | Rate | Direction (Output/Input) | GL_Code | ReturnBox | ReverseCharge | Active`

| Tax Code | Typical Use | Rate | Note |
| :--- | :--- | :---: | :--- |
| `ZATCA_S` | KSA Standard Rated (ZATCA Phase 2) | `15%` | Buyer/Seller TRN = **15 digits**, starts & ends with `3`; ISO UTC timestamp + UUID + XML hash |
| `ETA_S` | Egypt Standard VAT (ETA e-Invoice) | `14%` | Tax Reg No = **9 digits** (`Text @`); item codes require GS1/EGS standard codes |
| `UAE_S` | UAE FTA EmaraTax Standard | `5%` | Emirate breakdown required on Box 1a–1g |
| `EU_STD` / `EU_RC` | EU VAT / Reverse Charge B2B | Country rate / `0%` | Validate buyer VIES VAT ID; reverse-charge hits **both** Output + Input boxes |
| `ZR_0` | Zero-Rated Export / Qualifying Goods | `0%` | Track export customs declaration ref |
| `EX_0` | Exempt Supply | `0%` | Input VAT attribution rules may restrict recovery |

### 1.2 VAT Return Reconciliation & GL Tie-Out
```excel
TaxableSales : =SUMIFS(tblVAT[LineNet],tblVAT[Period],$B$2,tblVAT[Direction],"Output",tblVAT[TaxCode],"*_S")
OutputVAT    : =ROUND(SUMIFS(tblVAT[TaxAmt],tblVAT[Period],$B$2,tblVAT[Direction],"Output"), DecPlaces)
InputVAT     : =ROUND(SUMIFS(tblVAT[TaxAmt],tblVAT[Period],$B$2,tblVAT[Direction],"Input",tblVAT[Recoverable],"Y"), DecPlaces)
NetVAT_Due   : =ROUND(OutputVAT - InputVAT, DecPlaces)   ' + Payable, - Refundable credit

' Mandatory GL Tie-Out (must equal 0.00!)
GL_Output    : =-SUMIFS(tblJournal[NetSigned],tblJournal[AccountCode],"2130",tblJournal[Period_YM],$B$2,tblJournal[Status],"Posted")
GL_Input     : = SUMIFS(tblJournal[NetSigned],tblJournal[AccountCode],"1160",tblJournal[Period_YM],$B$2,tblJournal[Status],"Posted")
VAT_TieCheck : =IF(ROUND(NetVAT_Due - (GL_Output - GL_Input), DecPlaces)=0,"VAT TIED","CHECK GL DIFF")
```

### 1.3 E-Invoice Staging Pre-Flight Rules (Prevents Portal Rejections!)
- Store `SellerTRN`, `BuyerTRN`, `InvoiceUUID`, `PrevHash`, and `PostalCode` strictly as **Text (`@`)**.
- Enforce **line-level rounding**: `LineNet = ROUND(Qty * UnitPrice - Discount, 2)`, `TaxAmt = ROUND(LineNet * Rate, 2)`, `LineGross = LineNet + TaxAmt` — header total MUST equal `SUM` of rounded lines (zero 0.01 rounding rejection!).
- Use ISO-8601 date (`YYYY-MM-DD`) and time (`HH:MM:SSZ`) — never Arabic text dates or `12-hour AM/PM` strings inside export tables.
- Validate TRN length check:
  - KSA ZATCA: `=AND(LEN([@SellerTRN])=15,LEFT([@SellerTRN],1)="3",RIGHT([@SellerTRN],1)="3",ISNUMBER(--[@SellerTRN]))`
  - Egypt ETA: `=AND(LEN([@SellerTRN])=9,ISNUMBER(--[@SellerTRN]))`
- Credit/Debit Notes (`DocType 381/383`) must reference the **original invoice UUID/number** and reason code!

---

## 2. AR / AP Aging (`0–30 / 31–60 / 61–90 / 90+` Days)

Drive aging directly from open invoices (`tblAR_Invoices` / `tblAP_Bills`) anchored to **`AsOfDate`** (`$B$2` — **NEVER** `TODAY()` so historical month-end snapshots stay reproducible!).

```excel
OpenBal   : =ROUND([@InvoiceTotal] - SUMIFS(tblPayments[AllocAmt],tblPayments[InvoiceNo],[@InvoiceNo],tblPayments[PayDate],"<="&$B$2), DecPlaces)
DaysPast  : =IF([@OpenBal]<=0, 0, MAX(0, $B$2 - [@DueDate]))

' Bucket Columns (Current, 1-30, 31-60, 61-90, 90+)
Bkt_Curr  : =IF(AND([@OpenBal]>0,$B$2<=[@DueDate]), [@OpenBal], 0)
Bkt_0_30  : =IF(AND([@OpenBal]>0,[@DaysPast]>=1, [@DaysPast]<=30), [@OpenBal], 0)
Bkt_31_60 : =IF(AND([@OpenBal]>0,[@DaysPast]>=31,[@DaysPast]<=60), [@OpenBal], 0)
Bkt_61_90 : =IF(AND([@OpenBal]>0,[@DaysPast]>=61,[@DaysPast]<=90), [@OpenBal], 0)
Bkt_90p   : =IF(AND([@OpenBal]>0,[@DaysPast]>90), [@OpenBal], 0)

' Subledger-to-GL Control Tie-Out Gate (AR Control = 1130; AP Control = 2110)
AR_TieCheck: =IF(ROUND(SUM(tblAR_Invoices[OpenBal]) - GL_1130_Closing, DecPlaces)=0, "AR TIED", "AR DIFF")
```
*(Optional ECL / Doubtful Debt Allowance estimate: `=ROUND(Bkt_31_60*0.02 + Bkt_61_90*0.10 + Bkt_90p*0.40, DecPlaces)` — post `ADJ` JE: Dr `5390 Bad Debt` / Cr `1139 Allowance for Doubtful Accts`.)*

---

## 3. Bank Reconciliation Matching Engine

Compare **Bank Statement (`tblBankStmt`)** against **GL Bank Lines (`AccountCode = "1120"`)** as of `$B$2`:

### 3-Pass Matching Hierarchy (Run in Order!)
1. **Pass 1 — Exact Reference + Exact Amount:**
   `=IF(AND([@Ref]<>"",COUNTIFS(tblJournal[DocRef],[@Ref],tblJournal[AccountCode],"1120",tblJournal[NetSigned],[@SignedAmt])=1),"MATCH_P1","")`
2. **Pass 2 — Unique Amount within `±3` Banking Days (when Ref missing):**
   `=IF(COUNTIFS(tblJournal[AccountCode],"1120",tblJournal[NetSigned],[@SignedAmt],tblJournal[EntryDate],">="&([@ValDate]-3),tblJournal[EntryDate],"<="&([@ValDate]+3))=1,"MATCH_P2","REVIEW")`
3. **Pass 3 — Manual Grouping (batch deposits / split fees):** Assign shared `MatchGroupID` (`MG-001`) on both sides and verify `SUM(Bank) - SUM(GL) = 0.00`!

### Dual-Side Reconciliation Proof Box
| Bank Side | GL Book Side (`1120`) |
| :--- | :--- |
| Ending Balance per Bank Statement | Ending Balance per GL Trial Balance (`1120`) |
| `(+) Deposits in Transit` (GL Dr not on Bank) | `(+) Bank Credits not in GL` (interest, direct wires) |
| `(-) Outstanding Payments/Checks` (GL Cr not cleared) | `(-) Bank Fees / FX / NSF Debits not in GL` |
| **`= Adjusted Bank Balance`** | **`= Adjusted Book Balance`** |

**Gate:** `=IF(ROUND(AdjBank - AdjBook, DecPlaces)=0, "RECONCILED", "UNRECONCILED DIFF")` — post adjusting JEs for all Bank-only items before locking the month!

---

## 4. Fixed Assets Register & Depreciation (`SLN`, `DDB`, `SYD`)

### `tblFixedAssets` Schema
`AssetID | AssetName | Category | AcquireDate | InServiceDate | Cost | SalvageValue | UsefulLife_Yrs | Method (SLN/DDB/SYD) | AccumDepr_Open | NetBookValue | DeprExpense_Period | GL_Asset | GL_Accum | GL_DeprExp | CostCenter | Status (Active/Disposed/FullyDepr)`

### Dynamic Formula Supporting All 3 Methods (Monthly or Annual)
Assume `AgeMonth = (YEAR(EndDate)-YEAR(InService))*12 + MONTH(EndDate)-MONTH(InService) + 1`, `LifeMonths = UsefulLife_Yrs * 12`:

```excel
' Straight-Line (SLN) monthly
Monthly_SLN : =IF(OR(AgeMonth<1, AgeMonth>LifeMonths), 0, ROUND(SLN([@Cost],[@SalvageValue],[@LifeMonths]), DecPlaces))

' Double-Declining Balance (DDB) annual (floor at SalvageValue!)
Annual_DDB  : =IF(OR(YrIdx<1, YrIdx>[@UsefulLife_Yrs]), 0, ROUND(DDB([@Cost],[@SalvageValue],[@UsefulLife_Yrs],YrIdx,2), DecPlaces))

' Sum-of-Years'-Digits (SYD) annual
Annual_SYD  : =IF(OR(YrIdx<1, YrIdx>[@UsefulLife_Yrs]), 0, ROUND(SYD([@Cost],[@SalvageValue],[@UsefulLife_Yrs],YrIdx), DecPlaces))

' Unified Dispatcher (prevents over-depreciating past Salvage Value!)
Depr_ThisPeriod : =MAX(0, MIN([@Cost]-[@SalvageValue]-[@AccumDepr_Prev],
                   SWITCH([@Method],
                     "SLN", ROUND(SLN([@Cost],[@SalvageValue],[@LifeMonths]), DecPlaces),
                     "DDB", ROUND(DDB([@Cost],[@SalvageValue],[@UsefulLife_Yrs],[@YrIdx],2)/12, DecPlaces),
                     "SYD", ROUND(SYD([@Cost],[@SalvageValue],[@UsefulLife_Yrs],[@YrIdx])/12, DecPlaces), 0)))

NetBookValue    : =ROUND([@Cost] - ([@AccumDepr_Prev] + [@Depr_ThisPeriod]), DecPlaces)
```
**Monthly Posting JE (grouped by CostCenter):** Dr `5510 Depreciation Expense` · Cr `1290 Accumulated Depreciation`.
**Control Check:** `SUM(tblFixedAssets[Cost]) == GL 1210` and `SUM(tblFixedAssets[AccumDepr_End]) == -GL 1290`.
**Disposal Entry:** Dr Cash/Bank (`Proceeds`) + Dr `1290 Accum. Depr.` + Dr/Cr `Loss/Gain on Disposal` · Cr `1210 Asset Cost`.

---

## 5. Payroll & End-of-Service Benefit (`EOSB`) Accrual

### 5.1 Monthly Payroll Journal Summary
- **Dr** `5210 Salaries, Wages & Allowances` (Gross Pay)
- **Dr** `5215 Employer Social Insurance / GOSI`
- **Cr** `2140 Salaries Payable` (Net Pay to bank WPS/payroll file!)
- **Cr** `2145 Social Insurance / Payroll Tax Payable` (Employee + Employer shares)
- **Cr** `1170 Employee Loans / Advances` (Installment recoveries)

*(Store Employee `NationalID`/`Iqama` and `BankIBAN` strictly as Text `@`! Keep WPS bank export UTF-8 clean.)*

### 5.2 End-of-Service Benefit (`EOSB`) Accrual (GCC / MENA Labor-Law Pattern)
Standard formula structure (**verify exact statutory multiplier & resignation proration against local labor law — e.g., KSA Labor Law Art. 84–85, UAE Federal Decree-Law No. 33, Egypt Labor Law!**):

Common **Saudi-style full-award basis** example (half-month salary per year for first 5 years, 1 full month per year thereafter; monthly accrual = delta of cumulative entitlement):

```excel
' Years of Service as of Period EndDate ($B$2)
TenureYrs    : =MAX(0, ($B$2 - [@JoinDate]) / 365.25)

' Monthly EOSB Wage Basis (typically Basic + Housing + fixed Contractual Allowances per local law)
EOSB_Wage    : =[@BasicSalary] + [@HousingAllow] + [@TransportAllow]

' Cumulative Earned Liability (0.5x wage yrs 1-5; 1.0x wage yr 5+)
Cumul_EOSB   : =ROUND(IF([@TenureYrs]<=5,
                   [@TenureYrs] * 0.5 * [@EOSB_Wage],
                   (5 * 0.5 * [@EOSB_Wage]) + (([@TenureYrs]-5) * 1.0 * [@EOSB_Wage])), DecPlaces)

' Resignation Proration Factor (if modeling net-resignation vs IAS 19/full termination; KSA Art. 85 example):
' <2 yrs = 0%, 2-5 yrs = 1/3, 5-10 yrs = 2/3, 10+ yrs = 100%  (confirm contract/auditor policy!)
ResignFactor : =IF([@TenureYrs]<2,0,IF([@TenureYrs]<5,1/3,IF([@TenureYrs]<10,2/3,1)))

' Monthly Incremental Accrual Expense (prevents double-counting salary raises!)
EOSB_Accrual : =ROUND([@Cumul_EOSB] - [@PriorMonth_EOSB_Bal], DecPlaces)
```
**Monthly Posting JE:** Dr `5220 EOSB Service Cost Expense` · Cr `2230 EOSB Provision (Non-Current Liability)`.
*(Check: `SUM(tblEOSB[Cumul_EOSB]) == -GL 2230` — zero drift on audit! Note: for formal **IAS 19** actuarial valuation in large audited entities, include annual actuarial remeasurement gain/loss in OCI.)*
