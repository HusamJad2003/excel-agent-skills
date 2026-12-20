# Inventory Control, POS Billing, HR / Payroll & Equipment Maintenance (CMMS) Apps

Production workbook schemas, formulas, costing logic, alerts, and receipt/payslip/work-order blueprints distilled from top **Excel For Freelancers** apps, **1,001 Accounting videos**, and local `erp/`, `odoo/`, `zoho/` MP4s.

---

## 1. Inventory & Stock Control App (`tblItems`, `tblStockMoves`)

Never store inventory quantity only as an editable typed cell — derive on-hand stock from an append-only **Stock Movements Ledger** (`tblStockMoves`) so every purchase, sale, return, transfer, and adjustment is traceable.

### 1.1 Item Master (`tblItems`)
`SKU | Barcode | ItemName_EN | ItemName_AR | Category | BaseUoM | PurchaseUoM | UoM_Factor | ReorderLevel | SafetyStock | MaxStock | CostMethod (FIFO/WAC) | StandardCost | SalePrice | TaxCode | TrackBatch | TrackExpiry | DefaultBin | SupplierID | IsActive`

- Store `SKU` and `Barcode` strictly as **Text (`@`)** (preserves EAN-13/UPC leading zeros and avoids scientific notation `6.28E+12`).

### 1.2 Stock Movements Ledger (`tblStockMoves`)
`MoveID | MoveDate | MoveType (OPEN/PUR/SALE/RET_IN/RET_OUT/ADJ_IN/ADJ_OUT/XFER_IN/XFER_OUT) | DocRef | Warehouse | Bin | SKU | BatchNo | ExpiryDate | QtyIn | QtyOut | UnitCost | TotalCost | Notes`

### 1.3 Live Stock Position & Reorder Alert Formulas (on `ItemDashboard` / `tblItems`)

```excel
TotalIn       : =SUMIFS(tblStockMoves[QtyIn],  tblStockMoves[SKU],[@SKU])
TotalOut      : =SUMIFS(tblStockMoves[QtyOut], tblStockMoves[SKU],[@SKU])
OnHand        : =[@TotalIn] - [@TotalOut]
Reserved      : =SUMIFS(tblSalesOrders[OpenQty],tblSalesOrders[SKU],[@SKU],tblSalesOrders[Status],"Open")
Available     : =[@OnHand] - [@Reserved]

' Status Flag (Arabic toggle option: "إعادة طلب" / "نفد المخزون" / "متوفر")
StockStatus   : =IF([@Available]<=0,"OUT_OF_STOCK",
                   IF([@Available]<=[@ReorderLevel],"REORDER",
                   IF([@Available]>[@MaxStock],"OVERSTOCK","OK")))

SuggestedPO   : =IF([@Available]<=[@ReorderLevel], MAX(0, [@MaxStock]-[@Available]), 0)
```

**Conditional Formatting Rules on `StockStatus`:**
- `="OUT_OF_STOCK"` → Fill `#FEE2E2`, Font `#991B1B` (Bold)
- `="REORDER"` → Fill `#FEF3C7`, Font `#92400E` (Bold)
- `="OVERSTOCK"` → Fill `#DBEAFE`, Font `#1E40AF`
- `="OK"` → Fill `#DCFCE7`, Font `#166534`

### 1.4 Inventory Valuation: Weighted Average Cost (WAC) vs FIFO

**Weighted Average Cost (Perpetual Moving WAC — Excel-friendly):**
Add running helper columns inside `tblStockMoves` (sorted chronologically by `MoveDate`, `MoveID`):
- On Receipt (`QtyIn > 0`):
  `RunningQty = PrevQty + QtyIn`
  `RunningVal = PrevVal + (QtyIn * UnitCost)`
  `CurrentWAC = IFERROR(RunningVal / RunningQty, 0)`
- On Issue (`QtyOut > 0`):
  `IssueUnitCost = PrevWAC`
  `RunningQty = PrevQty - QtyOut`
  `RunningVal = PrevVal - (QtyOut * IssueUnitCost)`

*(For Periodic WAC across a period, use `=IFERROR(SUMIFS(TotalCost,QtyIn>0,SKU)/SUMIFS(QtyIn,SKU),0)`.)*

**FIFO Layer Formula (Formula-only, no VBA — Excel 365 `LET` / classic cumulative layers):**
Assign each receipt layer `CumIn_End = SUMIFS(QtyIn, SKU, [@SKU], MoveID, "<="&[@MoveID])` and `CumIn_Start = CumIn_End - QtyIn`. Against `TotalIssued = SUMIFS(QtyOut, SKU, [@SKU])`:
```excel
' Remaining unconsumed quantity in this specific receipt batch/layer
LayerRemainingQty : =MAX(0, MIN([@QtyIn], [@CumIn_End] - SUMIFS(tblStockMoves[QtyOut], tblStockMoves[SKU], [@SKU])))
LayerRemainingVal : =ROUND([@LayerRemainingQty] * [@UnitCost], 2)
```
Total FIFO Ending Inventory for SKU = `SUMIFS(LayerRemainingVal, SKU, sku_id)`. Zero VBA loops, 100% deterministic, audit-friendly!

### 1.5 Batch / Lot & Expiry Date Tracking (FEFO — First-Expired, First-Out)
Derived from local Zoho lessons `20` & `21` (`Batch Tracking and Expiry date` + `Expiry Date Report`):
```excel
' Remaining Qty for a specific SKU + BatchNo
BatchOnHand : =SUMIFS(tblStockMoves[QtyIn], tblStockMoves[SKU],[@SKU],tblStockMoves[BatchNo],[@BatchNo])
              -SUMIFS(tblStockMoves[QtyOut],tblStockMoves[SKU],[@SKU],tblStockMoves[BatchNo],[@BatchNo])

DaysToExpiry: =IF([@ExpiryDate]="","", [@ExpiryDate]-TODAY())

ExpiryAlert : =IF([@BatchOnHand]<=0,"DEPLETED",
                 IF([@DaysToExpiry]<0,"EXPIRED",
                 IF([@DaysToExpiry]<=30,"CRITICAL_30D",
                 IF([@DaysToExpiry]<=90,"WARNING_90D","SAFE"))))
```
Pick list sort order: `=SORT(FILTER(tblBatches, (tblBatches[SKU]=B2)*(tblBatches[BatchOnHand]>0)*(tblBatches[DaysToExpiry]>=0)), ExpiryColIndex, 1)` (FEFO).

### 1.6 Composite Items / Light BOM (Kits)
Map parent kit `KitSKU` → component `CompSKU` + `QtyPerKit` in `tblBOM`. Maximum buildable kits:
`=INT(MIN(BYROW(FILTER(tblBOM, tblBOM[KitSKU]=A2), LAMBDA(r, XLOOKUP(INDEX(r,2), tblItems[SKU], tblItems[Available], 0) / INDEX(r,3)))))`

---

## 2. Point of Sale (POS) Billing & Receipt App

Pattern distilled from *Excel For Freelancers* Touchscreen/Inventory POS templates:

### Required Tabs
`POS_Terminal` (dark/light UI shell, touch-sized buttons, barcode box) · `tblCart` (active invoice lines) · `tblPOS_Sales` (header archive) · `tblPOS_Lines` (line archive) · `tblCashDrawer` (shift open/close/X-Z report) · `Receipt_Print` (80mm thermal or A4 invoice template).

### Operational Flow (Zero-Error Checkout)
1. **Barcode Scan:** USB HID scanner acts as keyboard — outputs barcode string + `Enter`. Keep scan input cell (`B4`) unlocked and set VBA `Worksheet_Change` (or `Next Cell = B4`) so cashier never clicks back.
2. **Instant Lookup into Cart:**
   - Lookup `ItemName`, `SalePrice`, `TaxRate`, `Available` via `XLOOKUP(Barcode, tblItems[Barcode], ...)`.
   - Duplicate scan increments `Qty` by `+1` on the existing cart row instead of adding duplicate lines.
   - **Stock Guard:** Block sale if `CartQty > Available` (unless `AllowNegativeStock = "Y"`).
3. **Totals & Tender:**
   ```excel
   SubTotal  : =ROUND(SUM(tblCart[LineNet]), 2)
   Discount  : =ROUND(IF(DiscType="%", SubTotal*DiscInput, DiscInput), 2)
   TaxTotal  : =ROUND(SUM(tblCart[TaxAmt]), 2)
   GrandTotal: =ROUND(SubTotal - Discount + TaxTotal, 2)
   ChangeDue : =MAX(0, AmountTendered - GrandTotal)
   ```
4. **Complete Sale Trigger (Macro button):**
   - Generate sequential `ReceiptNo` (`POS-YYYYMMDD-0001`).
   - Append header to `tblPOS_Sales`, lines to `tblPOS_Lines`, negative `QtyOut` (`MoveType = "SALE"`) to `tblStockMoves`, and balanced double-entry rows to `tblJournal` (Dr Cash/Card `1110`/`1120`, Cr Sales `4110`, Cr Output VAT `2120`; Dr COGS `5110`, Cr Inventory `1140`).
   - Print `Receipt_Print` (80mm width: Page Setup `Paper Size` custom 72mm printable width, margins `0.1"`, `Fit to 1 page wide × 0 tall`).
   - Clear `tblCart`, reset tender, return focus to Barcode box.
5. **Shift Close (Z-Report):** Expected Cash = `OpeningFloat + CashSales - CashRefunds - PaidOuts`. `OverShort = CountedCash - ExpectedCash`.

---

## 3. HR, Attendance & Payroll Tracker

### Tables
- `tblEmployees`: `EmpID | FullName_EN | FullName_AR | NationalID (Text) | Dept | Role | JoinDate | ContractType | BasicSalary | HousingAllow | TransportAllow | BankIBAN (Text) | TaxBracket | SocialInsFlag | Status`
- `tblAttendance`: `AttID | WorkDate | EmpID | Shift | CheckIn | CheckOut | LateMin | WorkedHrs | OvertimeHrs | LeaveType (P/S/A/U/H)`
- `tblPayrollRun`: One row per employee per `YYYY-MM` period.

### Core Payroll Formulas (Safe & Auditable)

```excel
' Shift hours handling overnight crossover (MOD fixes negative midnight diff!)
WorkedHrs    : =IF(OR([@CheckIn]="",[@CheckOut]=""),0,ROUND(MOD([@CheckOut]-[@CheckIn],1)*24 - BreakHrs, 2))
OvertimeHrs  : =MAX(0, [@WorkedHrs] - StdShiftHrs)

' Monthly Gross & Proration (30-day payroll month convention; change denominator to 26 or actual days per labor law)
DailyRate    : =ROUND(([@BasicSalary]+[@HousingAllow]+[@TransportAllow]) / 30, 4)
HourlyRate   : =ROUND([@BasicSalary] / (30 * 8), 4)
OvertimePay  : =ROUND(SUMIFS(tblAttendance[OvertimeHrs],tblAttendance[EmpID],[@EmpID],tblAttendance[Month],$B$2) * [@HourlyRate] * 1.5, 2)
AbsenceDeduct: =ROUND(COUNTIFS(tblAttendance[EmpID],[@EmpID],tblAttendance[Month],$B$2,tblAttendance[LeaveType],"U") * [@DailyRate], 2)
GrossPay     : =ROUND([@BasicSalary]+[@HousingAllow]+[@TransportAllow]+[@OvertimePay]+[@Bonus], 2)
NetPay       : =ROUND([@GrossPay] - [@SocialInsEmp] - [@IncomeTax] - [@LoanDeduct] - [@AbsenceDeduct], 2)
```

### Payroll Accounting Tie-Out JE
- **Dr** `6110 Salaries & Wages Expense` = `SUM(GrossPay)`
- **Dr** `6115 Employer Social Insurance` = `SUM(SocialInsEr)`
- **Cr** `2130 Salaries Payable` = `SUM(NetPay)`
- **Cr** `2140 Social Insurance & Tax Payable` = `SUM(SocialInsEmp + SocialInsEr + IncomeTax)`
- **Cr** `1160 Employee Loans/Advances` = `SUM(LoanDeduct)`

*Guard:* Store `NationalID` and `BankIBAN` strictly as Text (`@`). Include a 1-page printable **Payslip** driven by an `EmpID` dropdown + `INDEX/MATCH` (plus optional VBA batch-PDF loop for all active employees).

---

## 4. Equipment Maintenance & Work Order CMMS App

Distilled from *Excel For Freelancers* `Maintenance Tracker` and local `erp/شرح نظام الصيانة` recordings:

### Tables
- `tblAssets`: `AssetID | AssetName | Category | Location | SerialNo | PurchaseDate | WarrantyEnd | Criticality (A/B/C) | Status (Active/Down/Retired) | PM_FreqDays | LastPMDate | NextPMDate`
- `tblWorkOrders`: `WO_ID | CreatedDate | AssetID | Type (PM/CM/Emergency) | Priority (Low/Med/High/Crit) | AssignedTech | IssueDesc | PartsCost | LaborHrs | LaborRate | TotalCost | StartTime | EndTime | DowntimeHrs | Status (Open/InProgress/OnHold/Closed) | ClosedDate`
- `tblPM_Log`: Completed preventive checklists linked to `WO_ID`.

### Key CMMS Formulas & KPIs
```excel
NextPMDate   : =IF([@PM_FreqDays]="","", [@LastPMDate]+[@PM_FreqDays])
PM_Status    : =IF([@NextPMDate]<TODAY(),"OVERDUE",IF([@NextPMDate]<=TODAY()+7,"DUE_SOON","SCHEDULED"))
DowntimeHrs  : =IF([@EndTime]="",0,ROUND(([@EndTime]-[@StartTime])*24,2))
WO_TotalCost : =ROUND([@PartsCost] + ([@LaborHrs]*[@LaborRate]), 2)

' Reliability KPIs
MTTR (hrs)   : =IFERROR(AVERAGEIFS(tblWorkOrders[DowntimeHrs],tblWorkOrders[Type],"CM",tblWorkOrders[Status],"Closed"),0)
PM Compliance: =IFERROR(COUNTIFS(tblWorkOrders[Type],"PM",tblWorkOrders[Status],"Closed",tblWorkOrders[ClosedDate],"<="&tblWorkOrders[DueDate])
                / COUNTIFS(tblWorkOrders[Type],"PM",tblWorkOrders[DueDate],"<="&TODAY()), 0)
```
Integrate **Inventory** (`tblStockMoves` with `MoveType = "ADJ_OUT"` / `DocRef = WO_ID`) so spare parts issued to a work order decrement warehouse stock and roll directly into asset maintenance cost.

---

## 5. Grounded Video & Template Sources
- *Excel For Freelancers* — [Powerful Point Of Sale (POS) Application In Excel](https://www.youtube.com/watch?v=C-jw10s8esw) · [Complete Inventory Management System In Excel](https://www.youtube.com/watch?v=Mh9cHoXaBug) · [POS With Inventory Masterclass](https://www.youtube.com/watch?v=SbjBgqzbA3w) · [Restaurant Touchscreen POS](https://www.youtube.com/watch?v=1xyvioUP8Ls) · [Excel Maintenance Tracker: Work Orders, Scheduler & Dashboard](https://www.youtube.com/watch?v=5hNvxqVNJOY) · [Complete Employee Payroll In Excel](https://www.youtube.com/watch?v=QjW7tmoPU9o) · [Mini ERP Application](https://www.youtube.com/watch?v=4_mbTZgfoz0) · [Invoice From Scratch With VBA](https://www.youtube.com/watch?v=99xVbVMABJ0) · [Work Order Tracker With Mobile Sync](https://www.youtube.com/watch?v=YayS7NP_xgY)
- *Odoo* — [Inventory Basics: Receive and Store Stock](https://www.youtube.com/watch?v=0r575dWbkMk)
- *Mohammad Ibrahim* — [مبادئ المحاسبة المالية - المخزون وطرق جرده وتقييمه](https://www.youtube.com/watch?v=tw_KBt6ONtE)
- *Zoho Inventory* — [Zoho Inventory Complete Walkthrough](https://www.youtube.com/watch?v=rEo_89YTd98)
- **Local MP4s:** `zoho/18 Wages And Salaries in Zoho Books...mp4`, `zoho/20 How to Enable Batch Tracking and Expiry date...mp4`, `zoho/21 Expiry Date Report on Zoho Books...mp4`, `zoho/29 Composite Items in zoho books...mp4`, `erp/شرح نظام الصيانة - ERP Maintenance Management System(360P).mp4`, `erp/HR Modules (ERP System)...mp4`.
