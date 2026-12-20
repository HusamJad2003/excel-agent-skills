# ERP, Odoo, Zoho, SAP, Onyx Pro, ERPNext, QuickBooks & Xero Import/Export Templates

Exact field-level mapping templates, import dependency order, and relational key strategies distilled from **620 ERP**, **1,573 Odoo**, and **1,458 Zoho** YouTube videos plus **120 local MP4s** (`erp/`, `odoo/`, `zoho/`, `محاسبة/`).

---

## 1. Universal 9-Step Migration Load Order (Never Break Dependencies!)

1. **Company Settings, Fiscal Year, Currencies & Branches** (multi-branch / multi-company first; see local `zoho/26 Activate Branches`).
2. **Chart of Accounts (COA)** (`account_code`, type, reconcilable flag, parent group).
3. **Taxes & Fiscal Positions** (`VAT 15%`, `14%`, `5%`, `0%`, Exempt, Reverse Charge).
4. **Units of Measure (UoM) & Categories** (Base unit + conversion ratios — see local `zoho/03 Units of Measurement`).
5. **Warehouses, Bins & Locations** (main store, branch stores, transit/scrap).
6. **Master Data: Customers, Vendors & Employees** (`Contacts` / `Partners`).
7. **Products / Items + Composite BOMs** (linked to Income, COGS, Inventory GL accounts & UoM).
8. **Opening Balances (Cutover Date − 1 Day)** — split cleanly across:
   - GL Opening Journal (`Dr = Cr`, routed through an `Opening Balance Equity / Migration Clearing` account `3999`!)
   - Open Customer Invoices (`AR` subledger — offsets `3999`, **never** double-hits `1130`!)
   - Open Vendor Bills (`AP` subledger — offsets `3999`, **never** double-hits `2110`!)
   - Opening Stock Quants with **Batch/Lot & Expiry Date** and unit cost (offsets `3999`!).
   - Verify `Closing Balance of 3999 Migration Clearing = 0.00`! If non-zero, opening balances are incomplete or duplicated.
9. **Ongoing Batch Uploads:** Purchase Orders, Vendor Bills, Sales Orders, Invoices, Credit Notes (Sales Returns), Debit Notes (Purchase Returns), Payments.

---

## 2. Odoo (17 / 18 / 19) Import CSV/XLSX Templates

In Odoo: navigate to any List View → **Favorites / Gear icon → Import records** (always click **Test** before **Import**!). Always include `id` (External ID like `mig_coa_1110`) to make imports **idempotent** (re-running updates, never duplicates).

### 2.1 Odoo Chart of Accounts (`account.account`)
```csv
id,code,name,account_type,reconcile,tax_ids/id
mig_coa_1110,1110,Cash on Hand,asset_cash,False,
mig_coa_1130,1130,Accounts Receivable,asset_receivable,True,
mig_coa_1140,1140,Inventory,asset_current,False,
mig_coa_2110,2110,Accounts Payable,liability_payable,True,
mig_coa_4110,4110,Sales Revenue,income,False,
mig_coa_5110,5110,Cost of Goods Sold,expense_direct_cost,False,
```
*Note (Odoo 17+):* `account_type` uses exact technical keys (`asset_receivable`, `asset_cash`, `asset_current`, `asset_fixed`, `liability_payable`, `liability_current`, `equity`, `income`, `expense`, `expense_direct_cost`, `expense_depreciation`). Export 1 existing record with "I want to update data" checked to confirm version-exact technical names.

### 2.2 Odoo Contacts (`res.partner`)
```csv
id,name,company_type,vat,email,phone,street,city,country_id,customer_rank,supplier_rank,property_payment_term_id
mig_cust_001,Al-Noor Trading LLC,company,300123456700003,ap@alnoor.example,+966501234567,King Fahd Rd,Riyadh,Saudi Arabia,1,0,30 Days
mig_vend_001,Delta Supply Co,company,310987654300003,sales@delta.example,+966559876543,Olaya St,Riyadh,Saudi Arabia,0,1,Immediate Payment
```

### 2.3 Odoo Products (`product.template`)
```csv
id,default_code,barcode,name,type,categ_id,uom_id,uom_po_id,list_price,standard_cost,taxes_id,supplier_taxes_id,tracking
mig_sku_001,SKU-00042,6281000000421,Coffee Beans 1kg,consu,Food / Beverage,kg,kg,65.00,42.50,VAT 15%,VAT 15%,lot
```
*(In Odoo 18+, storable goods use `type = consu` with `is_storable = True`; in Odoo 16/17 use `type = product`. Always verify by exporting 1 test item!)*

### 2.4 Odoo Opening Balance Journal Entry (`account.move` — One-Header / Multi-Line)
Leave parent header columns (`id`, `date`, `ref`, `journal_id`) **blank** on subsequent lines of the same entry!
```csv
id,date,ref,journal_id,line_ids/account_id/code,line_ids/name,line_ids/partner_id/id,line_ids/debit,line_ids/credit
mig_je_open,2025-12-31,Opening Balance 2026,Miscellaneous Operations,1110,Opening Cash,,25000.00,0.00
,,,,1120,Opening Bank,,180000.00,0.00
,,,,3100,Owner Capital,,0.00,205000.00
```

### 2.5 Odoo Opening Stock with Lots / Expiry (`stock.quant`)
```csv
location_id,product_id/default_code,lot_id,expiration_date,inventory_quantity
WH/Stock,SKU-00042,LOT-2026-A,2027-06-30,150
```
*(Enable **Lots & Serial Numbers** + **Expiration Dates** in Inventory → Settings BEFORE importing quants.)*

---

## 3. Zoho Books & Zoho Inventory Import Templates

In Zoho: **Settings → Module → Import** (UTF-8 CSV recommended; supports `.csv`, `.tsv`, `.xls`, `.xlsx`). Map Excel columns directly on the preview screen.

### 3.1 Zoho Chart of Accounts
`Account Name | Account Code | Account Type | Description | Parent Account | Currency | Account Status`
- Typical `Account Type` values: `Cash`, `Bank`, `Accounts Receivable`, `Stock`, `Other Current Asset`, `Fixed Asset`, `Accounts Payable`, `Other Current Liability`, `Equity`, `Income`, `Cost Of Goods Sold`, `Expense`.

### 3.2 Zoho Items (with UoM, Reorder & Batch/Expiry)
`Item Name | SKU | Description | Sales Price | Purchase Price | Usage unit | Account | Purchase Account | Inventory Account | Item Type | Reorder Point | Initial Stock | Initial Stock Rate | Batch Tracking | Tax Name | Tax Percentage | Branch Name`
- `Item Type`: `Inventory`, `Sales`, `Purchases`, `Sales and Purchases`.
- Enable **Unit of Measurement conversions** (`zoho/03 Units of Measurement`), **Batch Tracking** (`zoho/20`), and **Branches** (`zoho/26`) BEFORE importing items.
- **Composite Items (`zoho/29`):** Import base component SKUs first, then import Composite Items referencing exact component SKUs & quantities.

### 3.3 Zoho Opening Balances (`zoho/23`)
Use **Settings → Opening Balances** (not a manual JE!) to enter cutover date, GL balances, AR/AP customer/vendor open balances, and per-item stock value so Zoho links its internal Opening Balance Offset account cleanly.

### 3.4 Zoho Sales / Invoices / Credit Notes Batch Upload
`Invoice Date | Invoice Number | Customer Name | Due Date | Currency Code | Branch Name | Item Name | SKU | Quantity | Item Price | Discount | Tax Name | Tax Percentage | Status`
- Keep `Invoice Number` **identical** across multi-line rows of the same invoice; Zoho groups lines automatically by `Invoice Number`!
- Use **Credit Notes** module for Sales Returns and **Vendor Credits** for Purchase Returns (`zoho/11`, `zoho/12`, `zoho/22`).

---

## 4. SAP (B1 / S/4HANA), Onyx Pro, ERPNext, QuickBooks Online & Xero

| System | Native Import Tool | Key Template Quirks & Critical Rules |
| :--- | :--- | :--- |
| **SAP Business One** | Data Transfer Workbench (`DTW`) — Tab-delimited `.txt` or `.csv` | **Dual-row header** required (Row 1 = technical DB column e.g. `CardCode`, Row 2 = description/API field). `RecordKey` / `ParentKey` joins header (`OINV`) + lines (`INV1`). |
| **SAP S/4HANA** | Migration Cockpit (`LTMC` / `Migrate Your Data`) XML/XLSX | Never alter template sheet protection/hidden XML keys; validate G/L Account mapping & Profit Center rules before simulation. |
| **Onyx Pro (Ultimate Solutions)** | Excel Import utilities inside Inventory/GL screens (`Items`, `Opening Stock`, `JV`) | Watch **Arabic Windows-1256 vs UTF-8** encoding! Item codes, UoM codes (`1=Piece`, `2=Box`), and Cost Center codes must pre-exist in lookup tables (`erp/33 بيانات الاصناف...`). |
| **ERPNext (Frappe)** | **Data Import** tool (`CSV` / `XLSX`, UTF-8 no-BOM!) | Supports **Export Template** with exact mandatory `*` columns. Child tables (e.g., `Items` inside `Sales Invoice`) repeat parent row blank after row 1. Link `Company`, `Abbr`, `Warehouse`, and `Account` suffix (`Cash - COMP`). |
| **QuickBooks Online** | Gear → **Import Data** (Excel/CSV for COA, Customers, Vendors, Products, Invoices) | Strict 1-row headers; **Account Detail Type** must match QBO enum verbatim; multi-currency requires enabling before import; max ~1,000 rows per batch recommended. |
| **Xero** | **Accounting / Contacts / Products → Import** (exact official CSV templates) | Download Xero's template first; **never** change header text! Conversion Balances use `Conversion Date`; **Tracking Categories** map Region/Branch/Cost Center. |

---

## 5. Multi-UoM (Unit of Measure) Mapping Pattern

Avoid inventory corruption by normalizing every Excel item to **one Base Stock Unit** (`Piece`, `g`, `mL`, `m`):

| SKU | Item | BaseUoM (Stock) | AltUoM (Buy/Sell) | Factor to Base | Qty in AltUoM | BaseQty Imported |
| :--- | :--- | :--- | :--- | ---: | ---: | ---: |
| `SKU-010` | Bottled Water 500ml | `Bottle` | `Carton (24)` | `24` | `50` | `1,200` |
| `SKU-011` | Olive Oil | `Liter` | `Tin (16L)` | `16` | `10` | `160` |

**Excel Check Formula:** `=ROUND(QtyAlt * FactorToBase, 4)` and `UnitCost_Base = ROUND(UnitCost_Alt / FactorToBase, 4)`. Verify `AltQty * AltCost == BaseQty * BaseCost` (`< 0.01` rounding tolerance).

---

## 6. Grounded Video & Local MP4 Citations
- *ODOO IT YOURSELF* — [Save Time in ODOO by Importing Your Sales Orders](https://www.youtube.com/watch?v=wAHNnreO_8I) · [Odoo Historical Accounting Import Deep Dive (Part 1)](https://www.youtube.com/watch?v=MmH4p_SLh2I) · [Import Contacts in ODOO](https://www.youtube.com/watch?v=sbvbKadTZLc) · [I Built a Better Odoo Import Tool With AI](https://www.youtube.com/watch?v=iZrQSgWrkXk)
- *Cybrosys Technologies* — [Odoo 19 Opening Balance Import | GL, Receivables, Payables & Bank Balance](https://www.youtube.com/watch?v=4tLpdyWEhwA)
- *عبودي افندي - Abody Afandi* — [الدرس 23: إدخال الأرصدة الافتتاحية في زوهو بوكس (Opening Balance)](https://www.youtube.com/watch?v=YlwKdb0Crqk)
- *Stewart Gauld* — [Spreadsheets to Xero in 11 minutes](https://www.youtube.com/watch?v=QbqdYfFq24Q) · [Xero vs QuickBooks 2026](https://www.youtube.com/watch?v=0Uh4iBr6OLo)
- *محاسب ديجيتال* — [كورس QuickBooks بالعربي حلقة 1: تهيئة ودليل الحسابات وأرصدة افتتاحية](https://www.youtube.com/watch?v=JPRy00VhZSw)
- *Ultimate Solutions Egy* — [Onyx Pro ERP المحاضرة الأولى تهيئة نظام اونكس برو](https://www.youtube.com/watch?v=YsliTMPRcBg)
- *E-Accounting & ERP* — [اعداد شجرة الحسابات في odoo](https://www.youtube.com/watch?v=aJR8WNzTt80)
- **Local MP4s:** `erp/33 بيانات الاصناف شرح موسع في نظام الاونكس ERP(360P).mp4`, `erp/Onyx ERP System- التسويات الجردية - المخزون(360P).mp4`, `zoho/03 Units of Measurement in Zoho Books...mp4`, `zoho/20 How to Enable Batch Tracking...mp4`, `zoho/23 How To add opening Balance on Zoho Books...mp4`, `odoo/ادخال القيود اليومية Journal entries...mp4`, `محاسبة/برنامج erp المحاسبي شرح المشتريات(360P).mp4`.
