# Chart of Accounts (`1xxx–5xxx`), Double-Entry GL, 3-Stage Trial Balance & Financial Statements

Production-grade corporate accounting engine for Excel (standalone v1.2, LTR English & RTL Arabic). Covers the complete accounting cycle from Chart of Accounts setup through **Unadjusted → Adjusted → Post-Closing Trial Balance**, statutory **P&L / Balance Sheet / Indirect Cash Flow**, and **Month-End Close**.

---

## 1. Workbook Tab Blueprint

| Tab | Role | Excel Table | Edit Rule |
| :--- | :--- | :--- | :--- |
| `00_Control` | Period picker (`StartDate`, `EndDate`, `FiscalYear`), currency decimals (`2` or `3`), master status gates | — | Blue inputs only |
| `01_COA` | `1xxx–5xxx` Chart of Accounts master with hierarchy & statement mapping | `tblCOA` | Finance Lead |
| `02_Entities` | Customers, Vendors, Cost Centers, Tax Codes, Bank Accounts, Projects | `tblCustomers`, `tblVendors`, `tblCostCenters`, `tblTax` | Finance Lead |
| `03_Journal` | Append-only Double-Entry General Journal (regular, accruals, reversals, closing) | `tblJournal` | Staging → Post |
| `04_GL_Viewer` | Filterable General Ledger per Account Code with running balance | Dynamic array | Formulas only |
| `05_TrialBalance` | **3-Stage Trial Balance:** Unadjusted / Adjusting / Adjusted / Closing / Post-Closing | Formulas only | Read-only |
| `06_Statements` | P&L (Income Statement), Balance Sheet (`A = L + E`), Indirect Cash Flow | Formulas only | Read-only |
| `07_Subledgers` | AR/AP Aging, Bank Recon, Fixed Assets, Payroll & EOSB (see companion ref) | Structured tables | Module owners |
| `08_Close_Archive` | Locked monthly/annual snapshots (`Paste Values`) + Month-End Close checklist | — | Immutable |

---

## 2. Standard Corporate Chart of Accounts (`1xxx–5xxx`)

Store `AccountCode` strictly as **Text (`@`)** (`1110`, `1110.01`, `0100`). Only leaf accounts (`IsPostable = "Y"`) appear in Journal Data Validation dropdowns.

| Code Block | Class | Normal Bal | Statement | Sub-Groups | Arabic Label |
| :--- | :--- | :---: | :---: | :--- | :--- |
| `1000–1999` | **Assets** | Dr | BS | `11xx` Current (Cash, Bank, AR, Inventory, Prepaids, Input VAT) · `12xx` Non-Current (PP&E, Intangibles, `129x` Contra Accum. Depr.) | الأصول |
| `2000–2999` | **Liabilities** | Cr | BS | `21xx` Current (AP, Accrued Exp, Output VAT, Salaries Payable, Short Debt) · `22xx` Non-Current (Loans, Lease, **EOSB Provision `2230`**) | الالتزامات |
| `3000–3999` | **Equity** | Cr | BS | `31xx` Share/Owner Capital · `32xx` Retained Earnings & Statutory Reserve · `33xx` Current Year P&L / Income Summary · `39xx` Drawings/Dividends | حقوق الملكية |
| `4000–4999` | **Revenue** | Cr | P&L | `41xx` Operating Sales/Services · `42xx` Contra-Revenue (Returns/Discounts) · `48xx` Other/FX Gain | الإيرادات |
| `5000–5999` | **Costs & Expenses** | Dr | P&L | `51xx` COGS/Direct Costs · `52xx` Salaries & Benefits (incl. EOSB) · `53xx` G&A/Rent/Utilities · `54xx` Selling & Marketing · `55xx` Depreciation/Amort. · `56xx` Finance Costs/Zakat/Income Tax | التكاليف والمصروفات |

*(If an entity already uses `1xxx–7xxx`, preserve its numbering and map every code cleanly via the `AccountClass` and `ReportLine` columns — never force destructive re-numbering mid-year!)*

### `tblCOA` Required Schema
`AccountCode | AccountName_EN | AccountName_AR | AccountClass | SubGroup | NormalBalance (Dr/Cr) | Statement (BS/PL) | ReportLine | CF_Bucket | ParentCode | IsPostable (Y/N) | ControlType (None/AR/AP/Bank/Inv/FA/Tax) | Currency | IsActive`

### Core Seed Accounts (Excerpt)

| Code | AccountName_EN | AccountName_AR | Class | Normal | CF_Bucket |
| :--- | :--- | :--- | :--- | :---: | :--- |
| `1110` | Cash on Hand | النقدية بالصندوق | Asset | Dr | Cash |
| `1120` | Bank Operating Account | البنك - الحساب الجاري | Asset | Dr | Cash |
| `1130` | Accounts Receivable (Control) | الذمم المدينة - عملاء | Asset | Dr | WC_Op |
| `1140` | Inventory | المخزون السلعي | Asset | Dr | WC_Op |
| `1150` | Prepaid Expenses | مصروفات مدفوعة مقدماً | Asset | Dr | WC_Op |
| `1160` | Input VAT Receivable | ضريبة مدخلات مستردة | Asset | Dr | WC_Op |
| `1210` | Property, Plant & Equipment | الممتلكات والآلات والمعدات | Asset | Dr | Investing |
| `1290` | Accumulated Depreciation | مجمع الإهلاك | Asset (Contra) | Cr | NonCash |
| `2110` | Accounts Payable (Control) | الذمم الدائنة - موردون | Liability | Cr | WC_Op |
| `2120` | Accrued Expenses | مصروفات مستحقة | Liability | Cr | WC_Op |
| `2130` | Output VAT Payable | ضريبة مخرجات مستحقة | Liability | Cr | WC_Op |
| `2140` | Salaries & Wages Payable | رواتب وأجور مستحقة | Liability | Cr | WC_Op |
| `2230` | EOSB Provision (End-of-Service) | مخصص مكافأة نهاية الخدمة | Liability | Cr | NonCash |
| `3100` | Paid-In Capital | رأس المال المدفوع | Equity | Cr | Financing |
| `3200` | Retained Earnings | الأرباح المبقاة | Equity | Cr | Financing |
| `3300` | Income Summary (Closing) | ملخص الدخل (إقفال) | Equity | Cr | None |
| `4110` | Sales / Service Revenue | إيرادات المبيعات والخدمات | Revenue | Cr | NetIncome |
| `4210` | Sales Returns & Discounts | مردودات وخصومات المبيعات | Revenue (Contra) | Dr | NetIncome |
| `5110` | Cost of Goods Sold | تكلفة البضاعة المباعة | Cost/Exp | Dr | NetIncome |
| `5210` | Salaries, Wages & Allowances | رواتب وأجور وبدلات | Cost/Exp | Dr | NetIncome |
| `5220` | EOSB Service Cost Expense | مصروف نهاية الخدمة | Cost/Exp | Dr | NonCash |
| `5310` | Rent & Occupancy Expense | مصروف الإيجار | Cost/Exp | Dr | NetIncome |
| `5510` | Depreciation Expense | مصروف الإهلاك | Cost/Exp | Dr | NonCash |
| `5610` | Income Tax / Zakat Expense | مصروف ضريبة الدخل / الزكاة | Cost/Exp | Dr | NetIncome |

---

## 3. Double-Entry Journal (`tblJournal`) — Regular, Accruals & Reversals

### Schema (One Row Per Debit or Credit Line)
`LineID | EntryNo | EntryDate | Period_YM | EntryType (OPEN/REG/ADJ/REV/CLOSE) | DocRef | SourceModule | AccountCode | AccountName | CostCenter | EntityID | TaxCode | Description | Debit | Credit | NetSigned | Status (Draft/Posted) | LineValid | EntryBalanced | ReversesEntryNo | PostedBy | PostedAt`

### Key Control Formulas
Use cell `DecPlaces` (`$C$4`: `2` for USD/EUR/SAR/AED/EGP, `3` for KWD/BHD/OMR/JOD) to eliminate IEEE-754 floating-point dust (`1E-13`).

```excel
' ISO Period Tag
=TEXT([@EntryDate],"yyyy-mm")

' Signed Amount (+ = Debit, - = Credit)
=ROUND([@Debit]-[@Credit], DecPlaces)

' Line Validation Gate (rejects negatives, dual Dr+Cr, or non-postable summary codes)
=IF(OR([@Debit]<0,[@Credit]<0,AND([@Debit]>0,[@Credit]>0),AND([@Debit]=0,[@Credit]=0)),"ERR_AMOUNT",
   IF(XLOOKUP([@AccountCode],tblCOA[AccountCode],tblCOA[IsPostable],"N")<>"Y","ERR_NONPOSTABLE",
      IF(AND(XLOOKUP([@AccountCode],tblCOA[AccountCode],tblCOA[ControlType],"None")="AR",[@EntityID]=""),"ERR_NEED_CUST",
         IF(AND(XLOOKUP([@AccountCode],tblCOA[AccountCode],tblCOA[ControlType],"None")="AP",[@EntityID]=""),"ERR_NEED_VEND","OK"))))

' Per-Entry Balance Check (blocks posting until Dr == Cr!)
=IF(ROUND(SUMIFS(tblJournal[Debit],tblJournal[EntryNo],[@EntryNo])
   -SUMIFS(tblJournal[Credit],tblJournal[EntryNo],[@EntryNo]), DecPlaces)=0,"BALANCED","OUT_OF_BAL")
```

### Workbook Master Balance Gate (Place on `00_Control` & `05_TrialBalance`)
```excel
=IF(ROUND(SUMIFS(tblJournal[Debit],tblJournal[Status],"Posted")
   -SUMIFS(tblJournal[Credit],tblJournal[Status],"Posted"), DecPlaces)=0,
   "GL BALANCED — "&TEXT(SUMIFS(tblJournal[Debit],tblJournal[Status],"Posted"),"#,##0.00"),
   "CRITICAL DIFF: "&TEXT(SUMIFS(tblJournal[Debit],tblJournal[Status],"Posted")
   -SUMIFS(tblJournal[Credit],tblJournal[Status],"Posted"),"#,##0.00"))
```

### Standard Accrual & Auto-Reversing Entries
| Scenario | Month-End Adjusting JE (`EntryType="ADJ"`) | Day-1 Next Month Reversal (`EntryType="REV"`) |
| :--- | :--- | :--- |
| **Accrued Rent / Utility** | Dr `5310 Rent` · Cr `2120 Accrued Exp` | Dr `2120 Accrued Exp` · Cr `5310 Rent` (when invoice posts later!) |
| **Prepaid Insurance Amtz.** | Dr `5330 Insurance` · Cr `1150 Prepaid` | No reversal (straight-line drawdown) |
| **Accrued Revenue (Unbilled)** | Dr `1135 Unbilled AR` · Cr `4110 Revenue` | Dr `4110 Revenue` · Cr `1135 Unbilled AR` |
| **Deferred Revenue Earned** | Dr `2150 Unearned Rev` · Cr `4110 Revenue` | No reversal |
| **Error Correction** | **Never delete!** Post `EntryType="REV"` with flipped Dr/Cr & `ReversesEntryNo = orig_JE` | — |

---

## 4. General Ledger Viewer (`04_GL_Viewer`) — Running Balance

Select `AcctCode` in `B2`, `StartDate` in `D2`, `EndDate` in `F2`:
```excel
' Opening Balance (strictly prior to StartDate, Posted only)
OpeningBal (B4): =SUMIFS(tblJournal[NetSigned],tblJournal[AccountCode],$B$2,tblJournal[EntryDate],"<"&$D$2,tblJournal[Status],"Posted")

' Filtered Ledger Lines (Excel 365 dynamic spill — header + rows)
=SORT(FILTER(
   HSTACK(tblJournal[EntryDate],tblJournal[EntryNo],tblJournal[DocRef],tblJournal[Description],tblJournal[Debit],tblJournal[Credit],tblJournal[NetSigned]),
   (tblJournal[AccountCode]=$B$2)*(tblJournal[EntryDate]>=$D$2)*(tblJournal[EntryDate]<=$F$2)*(tblJournal[Status]="Posted"),
   "No entries"), 1, 1)

' Running Balance (classic drag column beside spill, or SCAN in 365!)
=IF(A7="","",IF(ROW()=7,$B$4+G7,H6+G7))
' Display with Normal Balance sign tag:
=TEXT(ABS(H7),"#,##0.00") & IF(H7>=0," Dr"," Cr")
```

---

## 5. Three-Stage Trial Balance (`05_TrialBalance`)

Every corporate close tracks **Unadjusted → Adjustments → Adjusted → Closing → Post-Closing** in one audit matrix (`$B$2` = `StartDate`, `$B$3` = `EndDate`, `$A7` = `AccountCode`).

| Column Pair | Exact Formula Pattern (Dr / Cr shown net as signed `s` then split `MAX(0,s)` / `MAX(0,-s)`) |
| :--- | :--- |
| **Unadjusted (`OPEN` + `REG` + `REV` <= EndDate, excl. `CLOSE` & `ADJ`)** | `u = SUMIFS(NetSigned, Code, $A7, EntryDate, "<="&$B$3, Status, "Posted", EntryType, "<>ADJ", EntryType, "<>CLOSE")` → `Dr=MAX(0,u)`, `Cr=MAX(0,-u)` |
| **Adjustments (`ADJ` within period)** | `a_dr = SUMIFS(Debit, ..., EntryType, "ADJ")`, `a_cr = SUMIFS(Credit, ..., EntryType, "ADJ")` |
| **Adjusted TB (Pre-Close)** | `adj = u + (a_dr - a_cr)` → `Dr=MAX(0,adj)`, `Cr=MAX(0,-adj)` *(feeds P&L & Balance Sheet!)* |
| **Closing Entries (`CLOSE`, year-end only)** | `c_dr = SUMIFS(Debit, ..., EntryType, "CLOSE")`, `c_cr = SUMIFS(Credit, ..., EntryType, "CLOSE")` |
| **Post-Closing TB** | `pc = adj + (c_dr - c_cr)` → **ALL `4xxx–5xxx` accounts MUST equal `0.00`!** |

**Mandatory Totals Row Checks:** `SUM(Dr) - SUM(Cr) = 0.00` across **every single stage** (Unadjusted, Adjustments, Adjusted, Closing, Post-Closing)!

### Year-End Closing Sequence (`EntryType = "CLOSE"`)
1. Close Revenue (`4xxx`): Dr Revenue · Cr `3300 Income Summary`.
2. Close Costs/Expenses (`5xxx`): Dr `3300 Income Summary` · Cr Expenses.
3. Close Net Income/Loss (`3300`) → `3200 Retained Earnings` (and transfer statutory reserve if applicable).
4. Close Drawings/Dividends (`39xx`) → `3200 Retained Earnings`.

---

## 6. Statutory Financial Statements (`06_Statements`)

### 6.1 Profit & Loss (Income Statement — Multi-Step)
Use the **Adjusted TB** (`excl. CLOSE`!) for the period so closed fiscal years still report accurately:
```text
Gross Revenue (41xx)            - Contra Revenue (42xx)   = Net Revenue
- Cost of Goods Sold (51xx)                               = Gross Profit      [Gross Margin %]
- Operating Expenses (52xx–54xx) - Depreciation (55xx)    = Operating Profit  [EBIT / Operating Margin %]
+ Other Income / FX Gain (48xx)  - Finance/Tax (56xx)     = Net Income/(Loss) [Net Margin %]
```

### 6.2 Balance Sheet (`Assets = Liabilities + Equity`)
Cumulative `EntryDate <= EndDate` (`Posted`, `excl. CLOSE` when pulling unclosed earnings):
- **Current Assets** (`11xx`) + **Non-Current Assets** (`12xx` net of contra `129x`) = **Total Assets**
- **Current Liabilities** (`21xx`) + **Non-Current Liabilities** (`22xx`, incl. `2230 EOSB`) = **Total Liabilities**
- **Equity** (`31xx` + `32xx` + `39xx` + **Current Period Unclosed Net Income** if not yet closed to `3200`!) = **Total Equity**
- **Hard Gate:** `=IF(ROUND(TotalAssets-(TotalLiabilities+TotalEquity), DecPlaces)=0, "BS BALANCED", "OUT OF BALANCE")`

### 6.3 Cash Flow Statement (Indirect Method)
```text
  Net Income (from P&L)
+ Non-Cash Items (Depreciation 55xx, EOSB Service Cost 5220, Bad Debt Prov., Loss on Disposal)
- Δ Current Operating Assets (AR, Inventory, Prepaids, Input VAT)    [-(End - Beg)]
+ Δ Current Operating Liabilities (AP, Accruals, Output VAT, Sal.)   [+(End - Beg)]
= Cash Flow from Operating Activities (CFO)
  - CapEx (PP&E Additions) + Asset Disposal Proceeds                 = Cash Flow from Investing (CFI)
  + Debt Draws - Debt Repay + Capital Injections - Dividends         = Cash Flow from Financing (CFF)
  CFO + CFI + CFF                                                    = Net Change in Cash
  Beginning Cash (1110+1120) + Net Change                            = Ending Cash (CF)
  Tie-Out Gate: IF(ROUND(EndingCash_CF - EndingCash_BS, DecPlaces)=0, "CF TIED", "CF DIFF")
```

---

## 7. Month-End Close Checklist (12-Step Sign-Off)
1. [ ] All Sales, Purchase, Credit/Debit Notes, Cash/Bank receipts & payments posted (`0` `"Draft"` rows).
2. [ ] Zero `ERR_AMOUNT`, `ERR_NONPOSTABLE`, `ERR_NEED_CUST/VEND`, or `OUT_OF_BAL` flags in `tblJournal`.
3. [ ] `05_TrialBalance` Unadjusted Dr = Cr (`0.00`).
4. [ ] Bank Recon completed (`0.00` variance) & fee/interest `ADJ` entries posted.
5. [ ] AR Aging total == GL `1130` (`0.00` diff); AP Aging total == GL `2110` (`0.00` diff).
6. [ ] Stock valuation == GL `1140`; COGS JE posted if periodic.
7. [ ] Fixed Asset Depreciation `ADJ` entry posted (`Dr 5510 / Cr 1290`).
8. [ ] Payroll + Social Insurance + **EOSB monthly accrual** (`Dr 5220 / Cr 2230`) posted.
9. [ ] Accruals, Prepaids & Deferred Revenue `ADJ` entries posted (schedule Day-1 reversals!).
10. [ ] VAT Return summary ties to GL (`2130 Output - 1160 Input`).
11. [ ] `Adjusted TB` balanced, `BS BALANCED`, `CF TIED` (`0.00` diffs).
12. [ ] Snapshot statements to `08_Close_Archive` (`Paste Values`), lock prior period date guard, export A4 PDF pack!

---

## 8. Audit-Grade Close Controls (`EuSpRIG` + `ICAEW` Governance, `v1.6`)

Eliminate silent accounting misstatement risks (*Panko / Powell-Baker-Lawson / London Whale lessons*):
1. **Immutable Period-Lock Guard:** Store `Close_Lock_Date` inside `Config`; wrap journal/entry validations with `=[@Date] > Config!$B$4` so clerks cannot accidentally post into a closed month!
2. **Double-Entry Zero-Tolerance Gate (`Dr = Cr`):** Display a master close flag at the top of `Home`, `Dashboard`, and `GL_Check`: `=IF(ABS(ROUND(SUM(Dr)-SUM(Cr),2))<0.01,"BALANCED","UNBALANCED — STOP CLOSE")`. Block PDF board-pack export whenever `UNBALANCED`!
3. **Sub-Ledger to GL Tie-Outs (4 Mandatory Ties):**
   - `SUM(tbl_AR[Balance]) == GL 1130 (Accounts Receivable)`
   - `SUM(tbl_AP[Balance]) == GL 2110 (Accounts Payable)`
   - `SUM(tbl_Inventory[ExtCost]) == GL 1140 (Inventory)`
   - `Bank Statement Ending == GL 1110 (Bank) ± Outstanding Items`
4. **Source-Document & Cross-Reference Integrity:** Every posted JE row carries `DocRef`, `PostedBy`, `PostedAt` (static timestamp, never `=TODAY()`!), and `BatchID` so external auditors can trace `Trial Balance → GL → JE → Source PDF` in `<30 seconds`.
5. **Versioned Archive Snapshot:** At period close, **export static Values copy (`YYYY-MM_Closed_TB.xlsx`) + signed A4 PDF** to read-only backup storage — never let next month's `TODAY()` or `XLOOKUP` rewrite prior-year audited financials!
