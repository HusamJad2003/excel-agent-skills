# Accounting Statements, Double-Entry Ledger, Bank Reconciliation & VAT / E-Invoice Prep

Complete architecture and formula reference for building audit-ready accounting workbooks in Microsoft Excel (LTR English and RTL Arabic), distilled from **1,001 Accounting videos** (`ACCOUNTANT_ERP_ODOO_ZOHO_ANALYSIS.md`) and local ERP/accounting training recordings (`erp/`, `odoo/`, `zoho/`, `محاسبة/`).

---

## 1. Workbook Tab Architecture (Separation of Concerns)

| Tab | Role | Editable by Operator? | Excel Table Name |
| :--- | :--- | :--- | :--- |
| `00_Home` | Navigation shell, period selector, balance status pill | Period dropdown only | — |
| `01_COA` | Chart of Accounts master + report mapping | Admin only | `tblCOA` |
| `02_Entities` | Customers, Vendors, Cost Centers, Tax Rates, Banks | Admin only | `tblCustomers`, `tblVendors`, `tblCostCenters`, `tblTax` |
| `03_Journal` | Double-Entry General Journal (append-only, immutable once posted) | Staging → Post | `tblJournal` |
| `04_TrialBalance` | Computed Trial Balance (Opening, Period Dr/Cr, Closing) | Formulas only | — |
| `05_IS_BS_CF` | Income Statement, Balance Sheet, Indirect Cash Flow | Formulas only | — |
| `06_BankRecon` | Bank Statement import + Book-to-Bank Reconciliation | Statement import + Match flag | `tblBankStmt` |
| `07_VAT_EInvoice` | VAT Summary (Output/Input/Net) + E-Invoice pre-flight staging | Formulas + staging | `tblEInvStage` |
| `08_Archive` | Locked prior-year snapshots (`Paste Values` + read-only) | Never | — |

---

## 2. Chart of Accounts (`tblCOA`) Schema & Standard Numbering

Store `AccountCode` strictly as **Text (`@`)** to prevent Excel from stripping leading zeros or converting dotted codes (`1101.01`) into floats.

| Account Code Range | Type | Normal Balance | Financial Statement | Arabic Label (`AccountName_AR`) |
| :--- | :--- | :--- | :--- | :--- |
| `1000–1999` | Asset (`11xx` Current, `12xx` Fixed) | Debit | Balance Sheet | الأصول (متداولة / غير متداولة) |
| `2000–2999` | Liability (`21xx` Current, `22xx` Long-Term) | Credit | Balance Sheet | الالتزامات (متداولة / طويلة الأجل) |
| `3000–3999` | Equity (Capital, Retained Earnings, Drawings) | Credit | Balance Sheet | حقوق الملكية |
| `4000–4999` | Revenue (Sales, Services, Other Income) | Credit | Income Statement | الإيرادات |
| `5000–5999` | Cost of Goods Sold (COGS) | Debit | Income Statement | تكلفة المبيعات |
| `6000–6999` | Operating Expenses (Payroll, Rent, Utilities, Depr.) | Debit | Income Statement | المصروفات التشغيلية |
| `7000–7999` | Other Income / Finance Costs / Tax | Dr / Cr | Income Statement | إيرادات ومصروفات أخرى / ضريبة |

### Required Columns in `tblCOA`
`AccountCode | AccountName_EN | AccountName_AR | AccountType | SubCategory | NormalBalance | Statement | ReportLine | CashFlowBucket | ParentCode | IsPostable | IsActive | Currency`

**Key Guard:** Only leaf accounts (`IsPostable = "Y"`) appear in journal dropdowns. Parent summary rows (`1100 Current Assets`) are never postable — prevents double-counting when importing to Odoo, Zoho Books, or Onyx Pro.

### Starter Core Accounts (Ready to Seed)

| Code | AccountName_EN | AccountName_AR | Type | Normal | Statement | CashFlowBucket |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| `1110` | Cash on Hand | الصندوق / النقدية | Asset | Dr | BS | Cash |
| `1120` | Bank Operating Account | البنك - الحساب الجاري | Asset | Dr | BS | Cash |
| `1130` | Accounts Receivable | العملاء / الذمم المدينة | Asset | Dr | BS | Operating_WC |
| `1140` | Inventory | المخزون السلعي | Asset | Dr | BS | Operating_WC |
| `1150` | Input VAT Receivable | ضريبة القيمة المضافة - مدخلات | Asset | Dr | BS | Operating_WC |
| `1210` | Property, Plant & Equipment | الأصول الثابتة | Asset | Dr | BS | Investing |
| `1219` | Accumulated Depreciation | مجمع الإهلاك | Asset (Contra) | Cr | BS | NonCash |
| `2110` | Accounts Payable | الموردون / الذمم الدائنة | Liability | Cr | BS | Operating_WC |
| `2120` | Output VAT Payable | ضريبة القيمة المضافة - مخرجات | Liability | Cr | BS | Operating_WC |
| `2130` | Salaries & Wages Payable | الرواتب والأجور المستحقة | Liability | Cr | BS | Operating_WC |
| `3100` | Owner's Capital | رأس المال | Equity | Cr | BS | Financing |
| `3200` | Retained Earnings | الأرباح المبقاة | Equity | Cr | BS | Financing |
| `4110` | Sales Revenue | إيرادات المبيعات | Revenue | Cr | IS | NetIncome |
| `4120` | Sales Returns & Allowances | مردودات ومسموحات المبيعات | Revenue (Contra) | Dr | IS | NetIncome |
| `5110` | Cost of Goods Sold | تكلفة البضاعة المباعة | COGS | Dr | IS | NetIncome |
| `6110` | Salaries & Wages Expense | مصروف الرواتب والأجور | Expense | Dr | IS | NetIncome |
| `6120` | Rent Expense | مصروف الإيجار | Expense | Dr | IS | NetIncome |
| `6130` | Depreciation Expense | مصروف الإهلاك | Expense | Dr | IS | NonCash |

---

## 3. Double-Entry General Journal (`tblJournal`)

### Schema (One Row Per Journal Line)
`LineID | EntryNo | EntryDate | Period_YYYYMM | DocRef | SourceModule | AccountCode | AccountName | Description | CostCenter | EntityID | TaxCode | Debit | Credit | NetAmount | Status | EntryCheck | PostedBy | PostedAt`

### Core Validation & Control Formulas

```excel
' Period tag (YYYY-MM) — locale-safe ISO string
=TEXT([@EntryDate],"yyyy-mm")

' Account Name lookup from tblCOA (with legacy fallback comment)
=IFERROR(XLOOKUP([@AccountCode],tblCOA[AccountCode],tblCOA[AccountName_EN]),"INVALID_CODE")

' Signed Net Amount (positive = Debit, negative = Credit)
=ROUND([@Debit]-[@Credit],2)

' Reject negative entries or both Dr & Cr populated on same line
=IF(OR([@Debit]<0,[@Credit]<0,AND([@Debit]>0,[@Credit]>0)),"ERR_LINE",
   IF(XLOOKUP([@AccountCode],tblCOA[AccountCode],tblCOA[IsPostable],"N")<>"Y","ERR_NONPOSTABLE","OK"))

' Per-Entry Balance Check (must equal 0.00 before Status = "Posted")
=IF(ROUND(SUMIFS(tblJournal[Debit],tblJournal[EntryNo],[@EntryNo])
   -SUMIFS(tblJournal[Credit],tblJournal[EntryNo],[@EntryNo]),2)=0,"BALANCED","OUT_OF_BALANCE")
```

### Workbook-Wide Master Balance Gate (Place on `00_Home` & `04_TrialBalance`)

```excel
' Posted Debit vs Credit Check (rounded to 2 decimals to suppress IEEE-754 1E-13 dust)
=IF(ROUND(SUMIFS(tblJournal[Debit],tblJournal[Status],"Posted")
   -SUMIFS(tblJournal[Credit],tblJournal[Status],"Posted"),2)=0,
   "BALANCED ("&TEXT(SUMIFS(tblJournal[Debit],tblJournal[Status],"Posted"),"#,##0.00")&")",
   "UNBALANCED: "&TEXT(SUMIFS(tblJournal[Debit],tblJournal[Status],"Posted")
   -SUMIFS(tblJournal[Credit],tblJournal[Status],"Posted"),"#,##0.00"))
```

### Posting Rules & Audit Trail
1. **Append-Only Rule:** Never delete or overwrite a `"Posted"` journal row. Reverse errors with a compensating journal entry (`SourceModule = "Reversal"`, `DocRef = orig_EntryNo`).
2. **Entry Numbering:** Use predictable sequential IDs (`JE-2026-0001`, `SI-2026-0001`, `PI-2026-0001`, `CN-2026-0001`, `DN-2026-0001`, `PY-2026-0001`).
3. **Currency Precision:** Apply `ROUND(...,2)` (or `ROUND(...,3)` for KWD/BHD/OMR/JOD 3-decimal currencies!) at every tax, discount, and journal line calculation.

---

## 4. Trial Balance (`04_TrialBalance`)

Assume `StartDate` in `B2`, `EndDate` in `B3`, and `AccountCode` in `A6:A...` pulled from `tblCOA`:

```excel
' Opening Debit/Credit (strictly before StartDate; exclude Income Statement if closed, else carry forward)
Opening_Dr (D6): =MAX(0, SUMIFS(tblJournal[NetAmount],tblJournal[AccountCode],$A6,tblJournal[EntryDate],"<"&$B$2,tblJournal[Status],"Posted"))
Opening_Cr (E6): =MAX(0,-SUMIFS(tblJournal[NetAmount],tblJournal[AccountCode],$A6,tblJournal[EntryDate],"<"&$B$2,tblJournal[Status],"Posted"))

' Period Movements (StartDate <= EntryDate <= EndDate)
Period_Dr  (F6): =SUMIFS(tblJournal[Debit], tblJournal[AccountCode],$A6,tblJournal[EntryDate],">="&$B$2,tblJournal[EntryDate],"<="&$B$3,tblJournal[Status],"Posted")
Period_Cr  (G6): =SUMIFS(tblJournal[Credit],tblJournal[AccountCode],$A6,tblJournal[EntryDate],">="&$B$2,tblJournal[EntryDate],"<="&$B$3,tblJournal[Status],"Posted")

' Closing Balance (Dr / Cr)
Closing_Dr (H6): =MAX(0, D6-E6+F6-G6)
Closing_Cr (I6): =MAX(0,-(D6-E6+F6-G6))
```

**Totals row checks:**
- `SUM(Opening_Dr) - SUM(Opening_Cr) = 0.00`
- `SUM(Period_Dr)  - SUM(Period_Cr)  = 0.00`
- `SUM(Closing_Dr) - SUM(Closing_Cr) = 0.00`

*(Alternative `GROUPBY` dynamic summary in Excel 365: `=GROUPBY(tblJournal[AccountCode], HSTACK(tblJournal[Debit],tblJournal[Credit]), SUM, 0, 1, , tblJournal[Status]="Posted")` — faster ad-hoc audit check!)*

---

## 5. Financial Statements (`05_IS_BS_CF`)

### 5.1 Income Statement (Profit & Loss)
Pulls strictly from `ReportLine` / `AccountType` for `StartDate`..`EndDate` (`Posted` only). Revenue/COGS/Expense sign convention: present positive amounts for readability, subtract COGS & Expenses.

```excel
Gross Revenue   : =-SUMIFS(tblJournal[NetAmount],tblJournal[AccountCode],">=" & "4000",tblJournal[AccountCode],"<" & "4120",...)
' Safer: map ReportLine via helper column in tblJournal!
Net Revenue     : =-SUMIFS(tblJournal[NetAmount],tblJournal[ReportLine],"Revenue",tblJournal[Period_YYYYMM],$B$2,tblJournal[Status],"Posted")
COGS            : = SUMIFS(tblJournal[NetAmount],tblJournal[ReportLine],"COGS",   tblJournal[Period_YYYYMM],$B$2,tblJournal[Status],"Posted")
Gross Profit    : =NetRevenue - COGS
Gross Margin %  : =IFERROR(GrossProfit / NetRevenue, 0)
Operating Exp   : = SUMIFS(tblJournal[NetAmount],tblJournal[ReportLine],"OpEx",   tblJournal[Period_YYYYMM],$B$2,tblJournal[Status],"Posted")
EBIT / Op Profit: =GrossProfit - OperatingExp
Other / Finance : =-SUMIFS(tblJournal[NetAmount],tblJournal[ReportLine],"Other",  tblJournal[Period_YYYYMM],$B$2,tblJournal[Status],"Posted")
Net Income      : =EBIT + Other
```

### 5.2 Balance Sheet (`Assets = Liabilities + Equity`)
Cumulative (`EntryDate <= EndDate`, `Posted` only):
- **Total Assets** = `SUMIFS` where `Statement = "BS"` and `AccountType = "Asset"` (contra-asset `1219` naturally carries a Credit/negative `NetAmount` and reduces Gross PP&E automatically).
- **Total Liabilities** = `-SUMIFS` where `AccountType = "Liability"`.
- **Total Equity** = `-SUMIFS` where `AccountType = "Equity"` **PLUS Current Period Unclosed Net Income** (if Income Statement accounts `4xxx–7xxx` have not been closed to `3200 Retained Earnings` yet!).
- **Hard Balance Check:**
  ```excel
  =IF(ROUND(TotalAssets - (TotalLiabilities + TotalEquity), 2)=0, "BS BALANCED", "BS DIFF: " & TEXT(TotalAssets-(TotalLiabilities+TotalEquity),"#,##0.00"))
  ```

### 5.3 Indirect Cash Flow Statement
```text
Operating Cash Flow (OCF)
  = Net Income
  + Non-Cash Add-Backs (Depreciation, Bad Debt, Amortization — CashFlowBucket = "NonCash")
  - Increase in Current Operating Assets (AR, Inventory, Prepaid, Input VAT)
  + Increase in Current Operating Liabilities (AP, Output VAT, Accrued Salaries)
Investing Cash Flow (ICF)  = -(Ending PP&E Gross - Beginning PP&E Gross) + Asset Sale Proceeds
Financing Cash Flow (FCF)  = Change in Debt + Change in Capital - Dividends/Drawings
Net Change in Cash         = OCF + ICF + FCF
Ending Cash (Computed)     = Beginning Cash (1110+1120) + Net Change in Cash
Cash Reconciliation Gate   = IF(ROUND(EndingCash_CF - EndingCash_BS, 2)=0, "TIED", "DIFF")
```

---

## 6. Bank Reconciliation (`06_BankRecon`)

### Statement Import Table (`tblBankStmt`)
`StmtLineID | ValueDate | Description | Reference | BankDebit_Out | BankCredit_In | SignedBankAmt | MatchedDocRef | MatchStatus | RecPeriod`

### Dual-Side Reconciliation Summary
| Line | Side A: Bank Statement | Formula / Source | Side B: GL Book (`1120`) | Formula / Source |
| :--- | :--- | :--- | :--- | :--- |
| 1 | Ending Balance per Bank Statement | Manual / statement last row | Ending Balance per GL (`1120`) | `SUMIFS(tblJournal[NetAmount],...,"1120")` |
| 2 | `(+) Deposits in Transit` | Posted GL receipts not yet on bank | `(+) Bank Credits not in GL` (interest, direct wires) | `SUMIFS(tblBankStmt[BankCredit_In],MatchStatus,"Unmatched")` |
| 3 | `(-) Outstanding Checks / Payments` | Posted GL payments not yet cleared | `(-) Bank Charges / NSF / Auto-Debits` | `SUMIFS(tblBankStmt[BankDebit_Out],MatchStatus,"Unmatched")` |
| 4 | **`= Adjusted Bank Balance`** | `1 + 2 - 3` | **`= Adjusted Book Balance`** | `1 + 2 - 3` |
| 5 | **Unreconciled Variance Gate** | `=IF(ROUND(AdjBank-AdjBook,2)=0,"RECONCILED","DIFF")` | Post adjusting JE for Side B items! | Zero variance required to close |

### Fast Auto-Match Helper Formula
```excel
' Match bank line to GL cash line by exact Reference + Amount (or fallback Amount + ±3 days window)
=IF([@Reference]<>"",
   IF(COUNTIFS(tblJournal[DocRef],[@Reference],tblJournal[AccountCode],"1120",tblJournal[NetAmount],[@SignedBankAmt])>0,"AUTO_REF_MATCH","REVIEW"),
   IF(COUNTIFS(tblJournal[AccountCode],"1120",tblJournal[NetAmount],[@SignedBankAmt],
      tblJournal[EntryDate],">="&([@ValueDate]-3),tblJournal[EntryDate],"<="&([@ValueDate]+3))=1,"AUTO_AMT_DATE_MATCH","REVIEW"))
```

*(Note: Never auto-clear duplicate identical-amount transactions without reviewing the count `=1` guard above.)*

---

## 7. VAT / Tax Return & E-Invoice Pre-Flight Prep (`07_VAT_EInvoice`)

Covers regional compliance workflows observed across the library (KSA **ZATCA Phase 2**, Egypt **ETA**, UAE **EmaraTax FTA**, EU VAT, India GST).

### Tax Code Table (`tblTax`)
`TaxCode | Rate | Direction | GL_Account | ReportBox | ReverseCharge`
- `SR15` (15% Standard — KSA), `SR14` (14% Standard — Egypt), `SR05` (5% Standard — UAE), `ZR00` (0% Zero-Rated Exports), `EX00` (Exempt), `OS00` (Out of Scope), `RCM` (Reverse Charge Import).

### VAT Summary Box Formulas (Per Filing Period)
```excel
Taxable Sales Net  : =SUMIFS(tblEInvStage[LineNet],tblEInvStage[DocType],"Invoice",tblEInvStage[TaxCode],"SR*",tblEInvStage[Period],$B$2)
                     -SUMIFS(tblEInvStage[LineNet],tblEInvStage[DocType],"CreditNote",tblEInvStage[TaxCode],"SR*",tblEInvStage[Period],$B$2)
Output VAT (Box 1) : =ROUND(SUMIFS(tblEInvStage[TaxAmt],tblEInvStage[Direction],"Output",tblEInvStage[Period],$B$2),2)
Input VAT  (Box 2) : =ROUND(SUMIFS(tblEInvStage[TaxAmt],tblEInvStage[Direction],"Input", tblEInvStage[Period],$B$2),2)
Net VAT Due/(Ref.) : =ROUND(OutputVAT - InputVAT, 2)
GL Tie-Out Check   : =IF(ROUND(NetVATDue - (Closing_2120 - Closing_1150), 2)=0,"VAT_TIED_TO_GL","CHECK_GL_DIFF")
```

### E-Invoice Pre-Flight Staging Columns (`tblEInvStage`)
`InvoiceUUID | InvoiceNo | IssueDate | IssueTime_ISO | DocType (388/381/383) | SellerTaxID | BuyerTaxID | BuyerName | Currency | LineNo | ItemCode | ItemDesc | Qty | UnitPrice | LineDiscount | LineNet | TaxCode | TaxRate | TaxAmt | LineGross | PrevInvoiceHash | Status`

- **Rounding rule:** Calculate `LineNet = ROUND(Qty * UnitPrice - LineDiscount, 2)`, `TaxAmt = ROUND(LineNet * TaxRate, 2)`, `LineGross = LineNet + TaxAmt`. Invoice header total MUST equal `SUM` of rounded lines (zero penny drift on XML/JSON submission!).
- **Tax ID Validation:** Must be Text (`@`) — e.g., ZATCA TRN is exactly **15 digits** starting and ending with `3` (`=AND(LEN([@SellerTaxID])=15,LEFT([@SellerTaxID],1)="3",RIGHT([@SellerTaxID],1)="3")`).
- **Time Format:** ISO-8601 (`YYYY-MM-DD` and `HH:MM:SS`) — never localized Arabic text dates inside XML/CSV export columns.

---

## 8. Month-End Close Checklist
1. [ ] Post all Sales, Purchase, Credit/Debit Notes, Payroll, and Depreciation JEs (no `"Draft"` rows left in period).
2. [ ] Verify `tblJournal` has zero `ERR_LINE` / `ERR_NONPOSTABLE` / `OUT_OF_BALANCE` flags.
3. [ ] Tie `1130 AR` closing balance to Customer Aging total (`=0.00` diff) and `2110 AP` to Vendor Aging.
4. [ ] Tie `1140 Inventory` closing GL value to Stock Valuation sheet (`FIFO` or `WAC`).
5. [ ] Complete `06_BankRecon` (`RECONCILED`, adjusting JEs posted for fees/interest).
6. [ ] Tie `07_VAT_EInvoice` Net VAT to GL `2120 - 1150`.
7. [ ] Confirm `BS BALANCED` (`Assets = Liabilities + Equity`) and `Cash Flow TIED`.
8. [ ] Copy period statements to `08_Archive` (`Paste Values`) + export 1-page PDF pack (`A4` Landscape/Portrait).

---

## 9. Grounded Video & Local MP4 References
- *Accounting Stuff* — [ACCOUNTING BASICS: Debits and Credits Explained](https://www.youtube.com/watch?v=VhwZ9t2b3Zk) (3.1M views)
- *The Accounting Planet* — [كورس مبادئ المحاسبة المالية كامل في ساعتين فقط](https://www.youtube.com/watch?v=IQyRSzI0Bvs) (1.6M views)
- *Mahmoud Kamal Eid* — [المحاسبه الماليه — تمرين شامل (1) دفتر اليوميه والأستاذ وميزان المراجعه](https://www.youtube.com/watch?v=nfc5lN1jpi4) (787K views)
- *Mohammad Ibrahim* — [شجرة الحسابات - اتقنها لتصبح محاسب محترف](https://www.youtube.com/watch?v=6ZUcY3bc2SI) (120K views)
- *محاسبة تيوب* — [الترحيل من دفتر اليومية إلى دفتر الأستاذ وإعداد ميزان المراجعة](https://www.youtube.com/watch?v=1IzSgxVQavM) (186K views)
- *Zoho Books* — [Learn how to make your UAE VAT filing a one-step process with Zoho Books (EmaraTax)](https://www.youtube.com/watch?v=JXs9vcwLaCw)
- *Accounts Expert* — [Top 5 Reconciliation Hacks in Excel — AI + Manual](https://www.youtube.com/watch?v=au4WqShy2to)
- *Excel For Freelancers* — [General Journal In Excel: Build A Bookkeeping System With Accounts Register](https://www.youtube.com/watch?v=Js4pQR2ASsM) · [General Ledger In Excel: Chart Of Accounts & Split Transactions](https://www.youtube.com/watch?v=zaSDtSqCMY8) · [The Ultimate Excel Accounting Dashboard – Full Course](https://www.youtube.com/watch?v=9A9AC0_oaXw)
- **Local MP4s:** `zoho/30 How to handling VAT in Zoho Books...mp4`, `erp/الفاتورة الإلكترونية _ ماهو ERP System(360P).mp4`, `erp/شرح نظام لاونكس تسوية البنك وصرف العملة ومراكز التكلفة...mp4`, `odoo/Financial statements Reports in Odoo...mp4`, `محاسبة/(ERP) الدليل المحاسبي الشامل - شرح مبسط لتكوين شجرة حسابات...mp4`.
