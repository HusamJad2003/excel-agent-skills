# Duplicate & Anomaly Queue, Arabic Normalization, Audit Trail & Operator SLA KPIs

Production data-quality engineering formulas and logging patterns to catch hidden duplicates, Arabic spelling variants, out-of-range anomalies, silent edits, and operator error-rate drift.

---

## 1. Arabic & Whitespace Match-Key Normalization (Keep Legal Name Untouched!)

Never overwrite the legal/printed Arabic name (`أحمد إبراهيم الشركة`)! Create a **hidden/helper `MatchKey` column** purely for duplicate checks, fuzzy joins, and lookup reliability:

### Step-by-Step Pure-Excel Formula (`MatchKey`, Zero VBA!)
Assume raw name sits in `[@Raw_Name]`:
```excel
' 1) Strip CR/LF/tabs (CLEAN), non-breaking spaces CHAR(160), outer/double spaces (TRIM)
' 2) Strip Arabic Tatweel "ـ" (UNICHAR(1600)) and common Harakat diacritics (Fatha..Sukun: 1611–1618)
' 3) Unify Alef variants (أ/إ/آ -> ا), Alif Maqsura (ى -> ي), Ta Marbuta (ة -> ه)
' 4) Uppercase ASCII & collapse punctuation if needed for entity dedupe

=LET(
  s0, TRIM(CLEAN(SUBSTITUTE([@Raw_Name], CHAR(160), " "))),
  s1, SUBSTITUTE(s0, UNICHAR(1600), ""),
  s2, SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(s1,"أ","ا"),"إ","ا"),"آ","ا"),
  s3, SUBSTITUTE(SUBSTITUTE(s2,"ى","ي"),"ة","ه"),
  s4, SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(s3,UNICHAR(1614),""),UNICHAR(1615),""),UNICHAR(1616),""),UNICHAR(1617),""),
  s5, SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(s4,UNICHAR(1611),""),UNICHAR(1612),""),UNICHAR(1613),""),UNICHAR(1618),""),
  UPPER(TRIM(s5))
)
```
*(In Power Query M, write a reusable `fnNormalizeArabicKey(txt)` helper once using `Text.Replace` + `Text.Remove` across `{"\u064B".."\u0652","\u0640"}`!)*
- **Classic Bonus:** Normalize **Arabic-Indic digits (`٠١٢٣٤٥٦٧٨٩`) → Western digits (`0123456789`)** before running numeric/ID validations so `٠٥٠١٢٣` matches `050123`!

---

## 2. Duplicate & Anomaly Detection Queue

### 2.1 Multi-Layer Duplicate Checks (Within Batch + Cross-Sheet vs Master!)
```excel
' A. Exact Primary Key duplicate inside current staging batch
Dupe_InBatch : =IF(COUNTIF(tblStaging[Clean_Key], [@Clean_Key])>1, "DUP_BATCH", "OK")

' B. Cross-Sheet duplicate against already-posted Master table (blocks re-importing yesterday's file!)
Dupe_Master  : =IF(COUNTIF(tblMaster[PrimaryKey], [@Clean_Key])>0, "DUP_MASTER", "OK")

' C. Fuzzy Composite Duplicate (same Normalized Name + Date + Amount, even if Key differs!)
Dupe_Comp    : =IF(COUNTIFS(tblStaging[MatchKey],[@MatchKey],tblStaging[Clean_Date_ISO],[@Clean_Date_ISO],
                  tblStaging[Clean_Amount],[@Clean_Amount])>1, "SUSPECT_DUP", "OK")

' D. Cross-Sheet Name Collision (Customer already registered under different ID!)
Name_Exists  : =IF(COUNTIF(tblMaster[MatchKey], [@MatchKey])>0, "WARN_NAME_IN_MASTER", "OK")
```
*Note on `COUNTIF` > 15-digit trap:* Excel's `COUNTIF` converts **numeric-looking strings longer than 15 digits** into 15-digit floats! `"1234567890123451"` and `"1234567890123459"` **FALSELY MATCH** in `COUNTIF`!
- **Safe Fix for 16+ digit IDs/IBANs:** Wrap `SUMPRODUCT(--(tblMaster[PrimaryKey]=[@Clean_Key]))>0` (exact string compare, zero float truncation!) or compare inside Power Query / VBA `Dictionary`.

### 2.2 Anomaly Detection Rules (Numeric, Date & Reference)
```excel
' Z-Score Amount Outlier Flag (flags entries > 3 std devs from historical category mean)
Mean_Cat : =AVERAGEIFS(tblMaster[Amount], tblMaster[Category], [@Category])
SD_Cat   : =IFERROR(STDEV.S(FILTER(tblMaster[Amount], tblMaster[Category]=[@Category])), 0)
Outlier  : =IF(AND([@SD_Cat]>0, ABS([@Clean_Amount]-[@Mean_Cat])>3*[@SD_Cat]), "ANOMALY_3SIGMA", "OK")

' Impossible / Stale Date Guard (rejects future > +1 day or older than open fiscal period!)
Date_OK  : =IF(OR(NOT(ISNUMBER([@Clean_Date_ISO])), [@Clean_Date_ISO]>TODAY()+1, [@Clean_Date_ISO]<OpenPeriodStart), "ERR_DATE", "OK")

' Round-Number / Split-Threshold Watch (flags transactions just under approval limit, e.g. 9,990 vs 10,000!)
SplitFlg : =IF(AND([@Clean_Amount]>=ApprovalLimit*0.95, [@Clean_Amount]<ApprovalLimit), "WARN_NEAR_LIMIT", "OK")
```

### 2.3 Live Exception Queue View (Zero Manual Filtering!)
```excel
=FILTER(
   HSTACK(tblStaging[BatchID],tblStaging[SourceRowNo],tblStaging[Clean_Key],tblStaging[Clean_Name],tblStaging[RejectReason],tblStaging[OperatorID]),
   tblStaging[OverallStatus]="QUARANTINE",
   "0 Exceptions — Ready to Post")
```

---

## 3. Exception Quarantine & Rejection Reason Taxonomy

Standardize **fixed dropdown Reason Codes** so QA teams can Pareto-chart root causes instead of reading messy free text:

| Reason Code | Severity | Meaning | Required Resolution Action |
| :--- | :---: | :--- | :--- |
| `E01_MISSING_REQ` | Blocker | Mandatory field blank | Clerk fetches source doc & completes |
| `E02_DUP_PRIMARY` | Blocker | ID/Invoice already in Master/Batch | Verify if duplicate or amended version; cancel or append `_R1` |
| `E03_BAD_DATE` | Blocker | Non-date, future, or closed period | Confirm document date vs posting period |
| `E04_BAD_ID_LEN` | Blocker | TRN/NationalID/IBAN truncated or wrong length | Re-import from source as Text `@` (never repair guessed digits!) |
| `E05_INVALID_REF` | Blocker | Code missing from Master (`COA`/`SKU`/`Cust`) | Request Master Data team to register entity first |
| `E06_AMT_ANOMALY` | Review | `>3σ` outlier, negative qty, or near-limit split | Supervisor sign-off (`ApprovedBy`) to override |
| `E07_ENCODING_ERR` | Blocker | `???` / mojibake / formula-injection prefix | Re-export source in UTF-8 |

### Quarantine Log Table (`tblQuarantine`)
`Q_ID | BatchID | SourceRowNo | FieldName | BadValue | ReasonCode | DetectedAt | AssignedTo | CorrectedValue | ResolutionStatus (Open/Fixed/Rejected) | ResolvedBy | ResolvedAt | SupervisorSignOff`

*(Never delete resolved quarantine rows — keep closed history for monthly root-cause Pareto analysis!)*

---

## 4. Immutable Audit Trail (`tblAuditLog` — `Who / When / What / Old → New`)

For `.xlsx` non-macro books: append-only `CreatedBy`, `CreatedAt`, `ApprovedBy` columns + Excel **Version History** (OneDrive/SharePoint).
For **`.xlsm` desktop apps** (store `tblAuditLog` on an **`xlSheetVeryHidden`** tab, write-protected!):

```vba
Option Explicit
Private mOldValues As Object  ' Late-bound Scripting.Dictionary (Windows)

' Capture prior value(s) BEFORE edit completes (handles single cell safely; guard multi-cell!)
Public Sub Audit_CaptureSelection(ByVal Target As Range)
    On Error GoTo ErrExit
    If Target Is Nothing Then Exit Sub
    If Target.Cells.CountLarge > 250 Then Exit Sub
    Set mOldValues = CreateObject("Scripting.Dictionary")
    Dim c As Range
    For Each c In Target.Cells
        mOldValues(c.Address(False, False)) = CStr(c.Value2 & vbNullString)
    Next c
ErrExit:
End Sub

' Log Who | When | Sheet | Cell | OldValue | NewValue | Action
Public Sub Audit_LogChange(ByVal wsLog As Worksheet, ByVal Target As Range, ByVal ActionTag As String)
    On Error GoTo ErrExit
    Dim lo As ListObject
    Set lo = wsLog.ListObjects("tblAuditLog")
    If Target.Cells.CountLarge > 250 Then Exit Sub

    Application.EnableEvents = False
    Dim c As Range, newRow As ListRow, key As String, oldV As String
    For Each c In Target.Cells
        key = c.Address(False, False)
        oldV = ""
        If Not mOldValues Is Nothing Then
            If mOldValues.Exists(key) Then oldV = CStr(mOldValues(key))
        End If
        If oldV <> CStr(c.Value2 & vbNullString) Then
            Set newRow = lo.ListRows.Add
            newRow.Range(1, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
            newRow.Range(1, 2).Value = Environ$("USERNAME")
            newRow.Range(1, 3).Value = Target.Parent.Name & "!" & key
            newRow.Range(1, 4).Value = ActionTag
            ' Prefix quote stops formula injection in audit viewer!
            newRow.Range(1, 5).Value = "'" & Left$(oldV, 500)
            newRow.Range(1, 6).Value = "'" & Left$(CStr(c.Value2 & vbNullString), 500)
        End If
    Next c
ErrExit:
    Application.EnableEvents = True
End Sub
```
*(Mac compatibility note: `Scripting.Dictionary` is Windows-only — guard with `#If Mac Then` or store a single-cell `Private mLastAddr As String, mLastVal As String` fallback!)*

---

## 5. Operator Throughput & Error-Rate SLA KPI Dashboard

Track **team-level quality & fairness** (never punish speed alone — always pair throughput with First-Pass Yield!):

| KPI | Formula | Target SLA (Typical Back-Office) |
| :--- | :--- | :---: |
| **Records Entered / Hour** | `=IFERROR(COUNTIFS(tblStaging[OperatorID],$A7,tblStaging[ShiftDate],$B$2) / WorkHrs, 0)` | `45–120+` rec/hr *(depends on fields/doc)* |
| **First-Pass Yield (FPY %)** | `=IFERROR(COUNTIFS(...,[FirstPass],"Y") / TotalRecs, 0)` | **`>= 98.5%`** |
| **Defect / Error Rate %** | `=IFERROR(COUNTIFS(tblQuarantine[OperatorID],$A7,tblQuarantine[BatchDate],$B$2) / TotalRecs, 0)` | **`<= 1.5%`** *(critical ID/amt: **`< 0.2%`**)* |
| **Duplicate Escape Rate %** | `=IFERROR(DupesFoundPostAudit / PostedRecs, 0)` | **`0.0%`** |
| **Avg. Exception Turnaround (hrs)** | `=IFERROR(AVERAGEIFS(tblQuarantine[HoursToResolve],tblQuarantine[AssignedTo],$A7), 0)` | **`<= 4 hrs`** |
| **On-Time Shift Handover %** | `=IFERROR(COUNTIFS(tblHandovers[Status],"OnTime") / TotalShifts, 0)` | **`100%`** |

Add a **Pareto Bar + Cumulative % Line** over `tblQuarantine[ReasonCode]` (`E01–E07`) so leadership fixes the **top 2 root-cause validation gaps** every month instead of micromanaging clerks!
