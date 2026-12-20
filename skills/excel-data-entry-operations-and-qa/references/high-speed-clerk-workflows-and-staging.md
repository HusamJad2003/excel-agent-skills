# High-Speed Clerk Workflows, Append-Only Staging & Bulk CSV Hygiene

Operational playbook for zero-defect, high-volume data entry teams in Excel (English LTR & Arabic RTL) — eliminating manual copy-paste corruption, scientific notation loss, and lost rows between shifts.

---

## 1. High-Speed Keyboard Clerk Workflow (Zero Mouse!)

| Technique | Shortcut / Ribbon Path | Operator Speed Impact |
| :--- | :--- | :--- |
| **Tab-Only Unlocked Form** | Unlock input cells (`Ctrl+1 → Protection → Locked` OFF) → **Review → Protect Sheet** (uncheck *Select locked cells*, check *Select unlocked cells*) | Pressing `Tab`/`Enter` jumps **exclusively** input-to-input; impossible to break formulas! |
| **Static Timestamp (NOT `TODAY()`!)** | `Ctrl + ;` (date) · `Ctrl + Shift + :` (time) — on Arabic/non-US layouts use VBA stamp or macro button | Permanent entry timestamp that won't drift tomorrow! |
| **Copy Value Above** | `Ctrl + D` (fill down) or `Ctrl + '` (exact formula above) / `Ctrl + Shift + "` (value above) | Cuts repetitive vendor/date typing by 60% |
| **Built-In `Form...` Dialog** | QAT → More Commands → All Commands → **`Form...`** → click inside any `Ctrl+T` Table | Instant native record-by-record CRUD card with zero VBA! |
| **Pick From Drop-Down List** | `Alt + ↓` (inside contiguous column) | Zero typo matching of repeated text categories |
| **Flash Fill (Pattern Split/Join)** | Type 2 examples → **`Ctrl + E`** (always verify result rows — never trust blindly!) | Instant name/code/phone splitting |
| **AutoCorrect Shorthand** | File → Options → Proofing → AutoCorrect (e.g., `;;riy` → `Riyadh Branch 01`, `;;sar` → `Saudi Riyal`) | Expands repetitive standard text reliably (team-wide shared glossary!) |
| **Clear Filters Fast** | `Ctrl + Shift + L` toggle · **`Alt + D + F + S`** clear all active filters | Prevents accidentally skipping hidden filtered rows during handover |
| **Barcode Scanner Entry** | USB HID scanner configured with `Suffix = Enter`, single unlocked scan box, `Enter` moves to itself or Qty | Scan → Qty → Enter loop with zero mouse clicks |

*Warning:* Always double-check AutoFill drag handles on IDs (`ID-1001`) — drag increments numbers unintentionally; hold `Ctrl` or use Paste Values when repeating identical batch IDs!

---

## 2. Four-Stage Append-Only Staging Architecture (`Raw → Clean → Validate → Post`)

**Golden Rule:** Operators **NEVER** paste external drops directly into `tblMaster` or `tblJournal`! Every batch enters a **4-stage pipeline**:

```text
[1_RawDrop] ──(Power Query / Clean Formulas)──> [2_CleanStage]
                                                      │
                    ┌──(ALL gates PASS)───────────────┤
                    ▼                                 ▼ (ANY gate FAIL)
             [4_MasterPosted]                 [3_QuarantineLog]
             (Append-Only + Log)              (Fix & Re-submit w/ ReasonCode)
```

### Mandatory Batch Control Equation (Must Equal `0`!)
```excel
Batch_Check : =IF((Rows_Received - Rows_Posted - Rows_Quarantined)=0,
                  "BATCH COMPLETE ("&Rows_Received&")",
                  "LOST ROWS: "&(Rows_Received - Rows_Posted - Rows_Quarantined))
```
Also verify a **numeric control hash total** (e.g., `SUM(RawAmount) - SUM(PostedAmount) - SUM(QuarantinedAmount) = 0.00`) — catches dropped penny/truncated rows immediately!

### Stage-by-Stage Table Columns (`tblStaging`)
`BatchID | SourceRowNo | OperatorID | IngestedAt | Raw_Key | Raw_Name | Raw_Date | Raw_Amount | Clean_Key | Clean_Name | Clean_Date_ISO | Clean_Amount | Gate_Required | Gate_Type | Gate_Dupe | Gate_Range | Gate_Lookup | OverallStatus (READY/QUARANTINE/POSTED) | RejectReason | PostedAt`

---

## 3. Bulk Paste & 14+ Digit ID / CSV Hygiene (Zero Data Destruction!)

Excel converts any number with **`> 15` significant digits** (IBANs, National IDs, Credit Cards, long tracking numbers, Egyptian 14-digit National IDs, ZATCA 15-digit TRNs, EAN-13/14 barcodes) into **scientific notation (`2.9501E+13`) and permanently zeroes out digits beyond position 15**!

| Data Type | Required Excel Format | Safe Paste / Import Method |
| :--- | :---: | :--- |
| **14-digit National ID / 15-digit TRN** | **Text (`@`)** | Format target column `@` **first**, then `Paste Special → Values` (or Power Query `Type = Text`!) |
| **IBAN (22–34 chars)** | **Text (`@`)** | Never allow numeric parse; validate length per country (`SA`=24, `EG`=29, `AE`=23) |
| **Phone Numbers (`+9665...`, `05...`)** | **Text (`@`)** | Preserves leading `0` and `+` (remember to sanitize leading `=`, `+` formula risk!) |
| **EAN-13 / SKU (`004198...`)** | **Text (`@`)** | Never double-click `.csv`! Always import via **Data → From Text/CSV** |
| **Dates (Cross-Locale)** | **True Excel Date + display `yyyy-mm-dd`** | Never mix `DD/MM` and `MM/DD` strings in one column; parse explicitly in Power Query using culture (`"en-GB"` vs `"en-US"`) |
| **Untrusted Text Cells** | **Literal String** | Prefix `'` or check `=IF(OR(LEFT(A2,1)="=",LEFT(A2,1)="+",LEFT(A2,1)="-",LEFT(A2,1)="@"),"BLOCK_INJECTION","OK")` on external drops (except negative numbers!) |

### CSV Import Encoding Rules (`UTF-8 BOM` vs `No-BOM`)
1. **NEVER** double-click a UTF-8 Arabic CSV in Windows Explorer → Excel decodes with ANSI (`Windows-1252`) and destroys Arabic text into `Ø§Ù„Ø¹Ù…ÙŠÙ„`!
2. **Always** load via **Data → Get Data → From File → From Text/CSV**:
   - **File Origin:** `65001: Unicode (UTF-8)`
   - **Delimiter:** `,` Comma (or `;` / `\t` per source — inspect preview!)
   - **Data Type Detection:** **`Do not detect data types`** → set ID/SKU/Phone/IBAN columns explicitly to **Text** in Power Query!
3. **Exporting back out of Excel:**
   - **For Human opening in Excel (Arabic):** **CSV UTF-8 (Comma delimited)** (adds **BOM** `\xEF\xBB\xBF` so double-click displays Arabic cleanly).
   - **For Odoo / ERPNext / Python / API / DB loaders:** Strip BOM → save **UTF-8 NO-BOM** (`utf-8` in Python/PowerShell/ADODB.Stream) to prevent `\ufeffHeader` import errors!

---

## 4. Shift Handover Reconciliation Protocol

At every shift end (Morning → Evening → Night, or Daily Clerk Close), the outgoing clerk fills a 1-page **`Shift_Handover`** card and both clerks initial:

| Handover Metric | Formula / Source | Sign-Off Tolerance |
| :--- | :--- | :---: |
| **Batch IDs Touched** | Unique `BatchID` list for `ShiftDate` + `OperatorID` | Complete list |
| **Records Received / Posted / Quarantined** | `COUNTIFS(tblStaging[BatchID], ...)` | `Rec - Post - Quar = 0` |
| **Hash Sum (Control Total)** | `SUM(Raw_Amt) - SUM(Posted_Amt) - SUM(Quar_Amt)` | **`0.00`** |
| **Open Quarantine Backlog** | `COUNTIFS(tblStaging[OverallStatus],"QUARANTINE")` | Listed with Owner + ETA |
| **Last Posted Sequential ID** | `MAX` or last row ID (`ORD-20261220-0482`) | No skipped/missing numbers! |
| **Backup Snapshot Saved?** | Timestamped copy `Operations_20261220_ShiftA.xlsx` | **Yes** (never leave single copy!) |
| **Outgoing / Incoming Clerk Initials + Time** | Manual locked cell (`Ctrl+;` + `Ctrl+Shift+:`) | Required before logout |

---

## 7. Empirical Data-Entry Error Research & Why Visual Checking Fails (`v1.6`)

*Anchored to **Barchard & Pace (2011)** & **NIH clinical data-management audits** — full dossier: [`docs/research/excel-gsheets-studies-and-oss-projects.md`](../../../docs/research/excel-gsheets-studies-and-oss-projects.md).*

| Method | Typical Error Rate (Per Field) | Cost / Practicality | When to Mandate |
| :--- | :---: | :--- | :--- |
| **Single Human Entry (No Controls)** | **`0.5% – 4.0%`** *(raw clinical up to `6%`)* | `1×` labor | **Unacceptable** for cash, payroll, tax, or patient/ID records! |
| **Visual Self-Checking (Proofreading Own Screen)** | **`~0.8%` errors survive** | `1.3×` labor | **Scientifically unreliable** — brain sees what it *intended* to type! |
| **Batch Control Totals + Validation Rules** | Cuts numeric/missing-row errors dramatically | `1.05×` labor | **Default Baseline** on every Excel/Sheets intake batch (`Row Count + Sum Check + Checksum`!) |
| **Independent Double Data Entry (DDE)** | **`<= 0.01%`** | `2×` labor | Payroll bank transfers, high-value invoices, blind cash counts, master ID loads |

### Practical 3-Check Batch Gate (Near-DDE Safety Without `2×` Labor)
1. **Hash / Batch Sum Check:** Clerk reads **Total Invoice Amount + Record Count** off the paper batch *before* keying → Excel compares `SUM(Staged) - Control_Total = 0.00` (blocks `POST` button until `0.00`!).
2. **Primary-Key / Checksum Lock:** Length validation + `@` Text format for 14+ digit National IDs/IBANs + **Luhn / IBAN Mod-97** check where applicable.
3. **Blind Dual-Keying for Cash/High-Risk Totals:** Outgoing clerk counts denominations **blind** (`Expected_Cash` masked); incoming clerk independently recounts opening float → any delta flags `DISPUTE` immediately with immutable timestamp!
