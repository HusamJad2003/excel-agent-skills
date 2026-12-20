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

---

## 5. One-Formula `mailto:` Email Alerts (NO VBA, Works Everywhere!)

*Distilled from Leila Gharani's [`WBHKxZUYn34`](https://www.youtube.com/watch?v=WBHKxZUYn34) (`1.44M` views, 11 chapters) — **100% pure Excel formula** that opens the user's default mail client pre-addressed with dynamic Subject, CC, and Body!*

### Core Dynamic `HYPERLINK("mailto:...")` Formula
```excel
=IF([@DaysOverdue]<=0, "—",
  HYPERLINK(
    "mailto:" & [@Email]
    & "?cc=" & ENCODEURL([@ManagerEmail])
    & "&subject=" & ENCODEURL("Invoice Overdue: " & [@InvoiceID] & " (" & [@DaysOverdue] & "d)")
    & "&body=" & ENCODEURL(
        "Hello " & [@ContactName] & "," & CHAR(10) & CHAR(10)
        & "Invoice " & [@InvoiceID] & " for " & TEXT([@BalanceDue],"#,##0.00")
        & " was due on " & TEXT([@DueDate],"yyyy-mm-dd") & "." & CHAR(10)
        & "Please confirm payment schedule." & CHAR(10) & CHAR(10) & "Thank you."
      ),
    "✉ Send Reminder ↗"
  )
)
```
### Critical Production Caveats (from Chapter Walkthrough)
1. **Excel 255-Character `HYPERLINK` Hard Limit:** If the encoded `mailto:` string exceeds **`255` characters**, Excel returns **`#VALUE!`**. Keep bodies short (`<=160` raw chars after URL encoding `%20`/`%0A`), or switch to the **Outlook COM** / **Power Automate** template for longer HTML tables!
2. **Use `ENCODEURL()` for Arabic & Special Chars:** Spaces, `&`, `?`, and Arabic UTF-8 letters break raw `mailto:` strings in Outlook/Gmail unless wrapped in `ENCODEURL(...)` (Excel 2013+ Windows; Web/Mac fallback: `SUBSTITUTE(..., " ", "%20")` + `"%0A"` for line breaks).
3. **Helper Columns (`IF`, `TRIM`, `LEFT`):** Clean recipient emails (`TRIM(LOWER([@Email]))`) before building `mailto:` — a single trailing space breaks mail launch!
4. **Human-in-the-Loop Safe:** `mailto:` **never auto-sends** — it always opens a draft for human review!

---

## 6. Inbound Alert Monitoring: Pull Outlook Folder Emails via Power Query (No VBA!)

*Distilled from Leila Gharani's [`apBglZR9W60`](https://www.youtube.com/watch?v=apBglZR9W60) (`1.23M` views, 10 chapters) — turn bank-transfer confirmations, supplier invoices, and approval emails into a live auditable Excel Table!*

1. **Outlook Prep:** Create a dedicated Outlook Rule routing matching emails (e.g., subject contains `"Transfer"` or sender = bank domain) into a folder named **`\Inbox\Finance_Alerts`**.
2. **Connect in Excel:** `Data > Get Data > From Other Sources > From Microsoft Exchange` (or `Microsoft Exchange Online`).
3. **Select `Mail` Table:** Filter `Folder Path` **equals** `\Inbox\Finance_Alerts\` (exact trailing backslash!).
4. **Transform in Power Query:**
   - Keep only `Subject`, `Sender`, `DateTimeReceived`, `Body`, `HasAttachments`.
   - Expand `Sender` → extract `Address` & `Name`.
   - Extract invoice IDs / amounts from `Body.TextBody` using `Text.BetweenDelimiters` or regex via Office Scripts / Python.
   - Deduplicate on `Id` or `(Sender, Subject, DateTimeReceived)`.
5. **Load to Table (`tbl_BankEmails`) & Cross-Check:** Match incoming bank-transfer emails directly against POS `tbl_Shifts[Bank_Verified]` using `SUMIFS` / `XLOOKUP` — any unmatched claim becomes a live `Alerts` tab exception row!
6. **Refresh Cadence:** Set `Data > Queries & Connections > Properties > Refresh every 15 minutes` (only while workbook is open).

---

## 7. Arabic RTL Escalation Status Formula (Pure Excel 2016–365 Compatible)
```excel
=IF([@Status]="مسدد","مغلق ✓",
 IF([@DueDate]<TODAY(),"متأخر ("&(TODAY()-[@DueDate])&" يوم) ⚠",
 IF([@DueDate]<=TODAY()+7,"عاجل خلال أسبوع",
 IF([@DueDate]<=TODAY()+30,"قريب الاستحقاق","سليم"))))
```
*(Avoid `_xlfn.LET` / `IFNA` when distributing `.xlsx` files to older Windows Excel 2016/2019 machines or openpyxl writers — universal nested `IF` + `IFERROR` guarantees **0 `#NAME?` errors** everywhere!)*
