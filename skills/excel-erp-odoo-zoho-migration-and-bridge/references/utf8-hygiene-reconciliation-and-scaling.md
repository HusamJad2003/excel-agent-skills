# UTF-8 CSV Hygiene, Pre-Flight Validator, Reconciliation & Excel-vs-ERP Decision Matrix

Operational runbook for **zero-loss Arabic/English CSV exports**, automated pre-import auditing, cutover reconciliation, and deciding when an organization has outgrown Excel.

---

## 1. Arabic-Safe UTF-8 CSV Hygiene (No Mojibake, No `???`!)

Why Arabic text breaks during Excel ↔ ERP transfers:
- Clicking **"Save As → CSV (Comma delimited) (*.csv)"** in classic Windows Excel saves in **Windows-1252 / ANSI**, silently destroying Arabic letters into `?????`!
- Opening a **UTF-8 without BOM** CSV by double-clicking in Windows Excel mis-decodes Arabic into mojibake (`Ø§Ù„Ø¹Ù…ÙŠÙ„`).
- Conversely, **Odoo / ERPNext / Python** CSV parsers may treat a **UTF-8 BOM** (`\xEF\xBB\xBF`) as part of the first column name (breaking `id` → `\ufeffid`!).

### Target Encoding Matrix

| Direction / Tool | Save / Export Encoding | Delimiter | Safe Action |
| :--- | :--- | :--- | :--- |
| Excel → **Viewer / Human in Excel** | **UTF-8 with BOM** (`utf-8-sig`) | `,` (or `;` EU) | Displays Arabic cleanly on double-click |
| Excel → **Odoo / ERPNext / Python / API** | **UTF-8 NO-BOM** (`utf-8`) | `,` | Prevents `\ufeffid` header mismatch |
| Excel → **Zoho Books / Inventory** | **UTF-8** (`utf-8` or `utf-8-sig`) | `,` | Zoho strips BOM automatically, supports `.xlsx` |
| Excel → **Legacy Onyx Pro / Older Desktop** | Test `UTF-8` first, fallback `cp1256` (Windows-1256) | `,` / `\t` | Never use `cp1252`! Always test 5 Arabic rows first |
| Excel **Reading** an ERP UTF-8 CSV | Use **Data → From Text/CSV → File Origin: `65001: Unicode (UTF-8)`** | Auto | **NEVER** double-click raw ERP CSVs! |

### Classic CSV Corruption Traps & Fixes

| Trap | Symptom | Root Cause | Permanent Fix |
| :--- | :--- | :--- | :--- |
| **Dropped Leading Zeros** | `0501234567` → `501234567`, `00412` → `412` | Double-clicking CSV auto-parses Text as Number | Power Query `From Text/CSV` with `Data Type = Text`; prefix `=`/`@` formatted text in `.xlsx` |
| **Scientific Notation** | `6281000000421` → `6.281E+12` | EAN-13 Barcode / Tax ID parsed as float | Format column as Text (`@`) BEFORE pasting; never save over `.csv` after Excel auto-formats |
| **Day/Month Swap** | `03/07/2026` becomes July 3 instead of March 7 | US (`MM/DD`) vs UK/AR (`DD/MM`) locale | Force **ISO-8601 `YYYY-MM-DD`** across all staging CSVs |
| **Comma vs Semicolon Split** | Entire row crammed in Column A | European/Arabic Regional List Separator is `;` | Standardize CSV exports to `,` with RFC-4180 quoting (`"..."`) |
| **Hidden Line Breaks / Spaces** | `"SKU-01 "` fails lookup vs `"SKU-01"` | Web/ERP exports carry `CHAR(160)`, `\r\n`, tatweel `ـ` | Run `TRIM(CLEAN(SUBSTITUTE(cell,CHAR(160)," ")))` + normalize Alef (`أ/إ/آ`→`ا`) for match keys ONLY (keep legal Arabic name untouched!) |
| **Formula Injection Risk** | CSV cell starts with `=`, `+`, `-`, `@` | Untrusted user note/supplier name | Neutralize untrusted text exports before opening in Excel (prefix `'` when appropriate) |

---

## 2. Python Pre-Flight CSV Validator & UTF-8 Exporter

Run before **every** ERP/Odoo/Zoho upload (writes clean `utf-8` no-BOM for ERP + flags anomalies immediately):

```python
import csv
import re
from pathlib import Path
from collections import Counter

def validate_erp_csv(src: str, out_clean: str, key_col: str,
                     required_cols: list[str], date_cols: list[str] = (),
                     num_cols: list[str] = (), utf8_bom: bool = False) -> None:
    """Validate and rewrite an ERP import CSV cleanly (Arabic/Unicode safe)."""
    raw_bytes = Path(src).read_bytes()
    text = raw_bytes.decode("utf-8-sig")  # tolerates BOM on input
    reader = csv.DictReader(text.splitlines())
    headers = [h.strip() for h in (reader.fieldnames or [])]

    missing = [c for c in required_cols if c not in headers]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    iso_re = re.compile(r"^\d{4}-\d{2}-\d{2}$")
    sci_re = re.compile(r"^\d+(\.\d+)?[eE][+-]?\d+$")
    issues, cleaned, keys = [], [], []

    for i, row in enumerate(reader, start=2):
        r = {k.strip(): (v or "").replace("\u00a0", " ").replace("\r", " ").replace("\n", " ").strip()
             for k, v in row.items() if k}
        for c in required_cols:
            if not r.get(c):
                issues.append(f"Row {i}: empty required '{c}'")
        for c in date_cols:
            if r.get(c) and not iso_re.match(r[c]):
                issues.append(f"Row {i}: non-ISO date '{c}'='{r[c]}' (expect YYYY-MM-DD)")
        for c in num_cols:
            v = r.get(c, "").replace(",", "")
            if v:
                try:
                    float(v)
                    r[c] = v
                except ValueError:
                    issues.append(f"Row {i}: invalid number '{c}'='{r[c]}'")
        for k, v in r.items():
            if sci_re.match(v):
                issues.append(f"Row {i}: scientific notation in '{k}'='{v}' (data truncated?)")
            if "???" in v:
                issues.append(f"Row {i}: possible mojibake '???' in '{k}'")
        if key_col and r.get(key_col):
            keys.append(r[key_col])
        cleaned.append(r)

    dups = [k for k, n in Counter(keys).items() if n > 1]
    if dups:
        issues.append(f"Duplicate keys in '{key_col}': {dups[:15]}")

    if issues:
        print(f"VALIDATION FAILED ({len(issues)} issues):")
        for msg in issues[:40]:
            print("  -", msg)
        raise SystemExit(1)

    enc = "utf-8-sig" if utf8_bom else "utf-8"
    with open(out_clean, "w", encoding=enc, newline="") as f:
        w = csv.DictWriter(f, fieldnames=headers, quoting=csv.QUOTE_MINIMAL)
        w.writeheader()
        w.writerows(cleaned)
    print(f"OK: {len(cleaned)} clean rows -> {out_clean} ({enc})")
```

---

## 3. Cutover Execution Sequence (Sandbox → Production)

1. **Freeze & Snapshot:** Lock Excel ledger at cutover date (e.g., `2025-12-31 23:59`). Save read-only master backup `Cutover_Snapshot_20251231.xlsx`.
2. **Sandbox Dry-Run (100% of data, NOT 10 rows!):** Import into Odoo staging DB / Zoho test org / ERPNext test site. Log every warning, unmapped account, or rounding penny.
3. **Fix Source Excel, Never Patch in UI:** If row 412 fails, fix the mapping script/source Excel and re-run — ensures repeatable auditability.
4. **Production Import:** Load strictly in Section 1 dependency order (COA → Tax/UoM → Warehouses → Contacts → Products → Opening GL/AR/AP/Stock).
5. **Parallel Run (2–4 Weeks):** Run Excel & new ERP side by side for daily cash/sales spot checks before retiring Excel input sheets.

---

## 4. Post-Import Reconciliation Scorecard (Sign-Off Gate)

Every row MUST equal **`0.00` / `0`** before executive sign-off:

| Check | Source (Cutover Excel) | Target (New ERP Report) | Tolerance | Action if Non-Zero |
| :--- | :--- | :--- | :--- | :--- |
| Contact Count | `COUNTA(tblCustomers)` / `tblVendors` | ERP Customers / Vendors | `0` | Deduplicate / inspect skipped rows |
| Active SKU Count | `COUNTIF(tblItems[IsActive],"Y")` | ERP Active Products | `0` | Check UoM/category errors |
| Trial Balance Dr − Cr | `SUM(Dr) - SUM(Cr)` | ERP Trial Balance | `0.00` | Audit rounding lines & `3999` clearing |
| Migration Clearing `3999` | Target = `0.00` | ERP GL `3999` balance | `0.00` | Double-posted AR/AP or missing Equity offset |
| AR Aging Total | Excel Customer Aging | ERP Aged Receivable vs GL `1130` | `0.00` | Fix invoice credit notes / currency rates |
| AP Aging Total | Excel Vendor Aging | ERP Aged Payable vs GL `2110` | `0.00` | Fix vendor prepayments / bills |
| Stock Qty by SKU & Lot | `SUM(tblStockMoves)` | ERP Stock Valuation / Quants | `0` | Reconcile negative stock / UoM factor errors |
| Stock Total Value | FIFO / WAC Valuation | ERP GL `1140 Inventory` | `<= 0.05` (rounding) | Post penny adjustment JE to COGS |
| Bank Balance(s) | Reconciled Book `1120` | ERP Bank Balance | `0.00` | Enter unpresented checks / transit deposits |
| Arabic Name Spot-Check | 20 random Arabic records | ERP PDF Invoice Print | Visual OK | Re-export UTF-8 if broken shaping/`???` |

---

## 5. When Has a Company Outgrown Excel? (Decision Matrix)

Move to an ERP/Accounting system as soon as **3 or more** triggers turn red:

| Signal | Safe in Excel | Move to Zoho / QBO / Xero | Move to Odoo / ERPNext / Onyx Pro | Move to SAP / Oracle / D365 |
| :--- | :--- | :--- | :--- | :--- |
| **Concurrent Users** | 1–3 editors | 3–15 cloud users | 10–150+ multi-role | 150+ global enterprise |
| **Transactions / Month** | `< 3,000` lines | `3,000 – 30,000` | `20,000 – 500,000+` | Millions |
| **E-Invoice & Tax Mandate** | Staging only | Built-in ZATCA/EmaraTax/GST | Built-in / localized add-ons | Native global compliance |
| **Warehouses & POS** | 1 store, no live sync | 1–5 warehouses | Multi-branch POS + Barcode + MRP | Global supply chain |
| **Audit Trail & Approvals** | Manual (`xlsx` can be altered) | Full immutable log + roles | Full workflow approvals + Studio | SOX / enterprise GRC |
| **File Reliability** | `< 15 MB`, `< 2s` calc | Zero file-lock risk | PostgreSQL/MariaDB backend | Enterprise HA cluster |

**Practical Fit Guide (MENA & Global SMEs):**
- **Freelancer / Small Service / Lean Trading:** `Zoho Books` (strong Arabic VAT + ZATCA + Inventory add-on) or `Xero` / `QuickBooks Online`.
- **Growing Wholesale / Retail / Contracting / Manufacturing:** `Odoo` (modular: Accounting + Inventory + POS + CRM + HR) or `ERPNext` (100% open-source, strong accounting/stock).
- **Traditional GCC / Yemen / Egypt On-Premises Accounting:** `Onyx Pro` (Ultimate Solutions) or regional ERPs (`Daftra`, `Sajaya`, `Double Click`).
- **Large Multi-Entity / Regulated Group:** `SAP S/4HANA`, `SAP B1`, `Oracle NetSuite`, or `Dynamics 365`.

*Never kill Excel completely!* Keep Excel as the **staging, audit, reconciliation, financial modeling, and executive board-pack layer** connected to ERP via clean CSV/Power Query exports.
