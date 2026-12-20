# No-VBA Notification Bell Center, Overdue & Expiry Alerts

Pure-formula alert architecture that works cleanly in **`.xlsx` on Windows, Mac, Excel for Web, and Mobile** — zero macros required!

---

## 1. Home-Tab Notification Bell Badge

Place a sleek pill badge on the top-right (LTR) or top-left (RTL) of **`Home`**:
```excel
=HYPERLINK("#'Alerts'!A1",
  IF(Alerts!B6=0, "✓ All Clear (0)", "⚠ Alerts (" & Alerts!B6 & ")  ↗")
)
```
Pair with **Conditional Formatting**:
- `Alerts!B6 = 0` → Green fill `#ECFDF5`, bold text `#047857`.
- `Alerts!B6 > 0` → Red fill `#FEF2F2`, bold text `#991B1B`.

---

## 2. Master `Alerts` Tab Rollup Table (6 Standard Business Triggers)

| Alert Type | Severity | Live Count Formula (`Alerts!C8:C13`) | Recommended SLA |
| :--- | :---: | :--- | :--- |
| **Overdue AR Invoices** | `HIGH` | `=COUNTIFS(tblAR[Status],"Open",tblAR[DueDate],"<"&TODAY())` | Follow up same day |
| **Low Stock / Reorder Items** | `HIGH` | `=COUNTIFS(tblItems[Available],"<="&tblItems[ReorderLevel])` | Issue PO within 24h |
| **Expiring Contracts / Visas / Licenses (`<=30d`)** | `MED` | `=COUNTIFS(tblDocs[ExpiryDate],">="&TODAY(),tblDocs[ExpiryDate],"<="&TODAY()+30)` | Renew before `D-15` |
| **Expired Documents** | `CRIT` | `=COUNTIFS(tblDocs[ExpiryDate],"<"&TODAY(),tblDocs[Active],"Yes")` | Immediate freeze |
| **Unbalanced Journal Batches** | `CRIT` | `=COUNTIFS(tblJE_Summary[DiffAbs],">0.01")` | Block period close |
| **Data-Entry Rejections / Dupes** | `MED` | `=COUNTIFS(tblStaging[QA_Flag],"<>"&"OK")` | Resolve before shift end |

**Total Open Alerts (`Alerts!B6`):** `=SUM(C8:C13)`

---

## 3. Tiered Expiry Status Badge (`30 / 15 / 7 / EXPIRED`)

```excel
=LET(
  d, [@ExpiryDate] - TODAY(),
  IF([@Status]="Renewed", "CLOSED",
  IF(d < 0,  "EXPIRED (" & ABS(d) & "d ago)",
  IF(d <= 7, "URGENT: " & d & "d",
  IF(d <= 15,"SOON: " & d & "d",
  IF(d <= 30,"WATCH: " & d & "d", "OK")))))
)
```
*(Fallback without `LET` for Excel 2016/2019: nested `IF` referencing `[@ExpiryDate]-TODAY()`.)*

---

## 4. Dynamic `FILTER` Priority Queue + `HYPERLINK` Jump-to-Row

Pull ONLY actionable rows onto `Alerts!B16` automatically:
```excel
=SORT(
  FILTER(
    tblAR,
    (tblAR[Status]="Open")*(tblAR[DueDate]<TODAY()+7),
    "No urgent invoices"
  ),
  5, 1
)
```
Add a clickable **`Open Row`** link column beside each row (or static table row):
```excel
=HYPERLINK("#'AR_Ledger'!A" & MATCH([@InvoiceID], AR_Ledger!A:A, 0), "Jump ↗")
```
*(Note: Keep `TODAY()` out of static historical archive snapshots — only use inside live `Alerts` / `KPI` tabs.)*
