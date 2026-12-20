# Custom Data Validation, Cascading Dropdowns, Duplicates & Barcodes

Production formulas and scanner workflows for keeping entered data **100% clean at the point of entry** — including dynamic Excel 365 & legacy cascading dropdowns, duplicate blockers, timestamps, and USB/phone barcode workflows.

---

## 1. Essential Data Validation Rules (`Data > Data Tools > Data Validation`)

*Always fill both **`Input Message`** (short micro-hint) and **`Error Alert`** (`Style: Stop`, clear fix instruction!).*

| Validation Need | Allow Type | Exact Formula / Rule (Applied to `C2:C500`) | Traps Prevented |
| :--- | :--- | :--- | :--- |
| **Static short list (`<=10`)** | `List` | `High,Medium,Low` *(use `;` on EU locales!)* | Typos in status tags |
| **Dynamic Table list (Best!)** | `List` | `=tbl_Categories[Category]` or `=$H$2#` (spill ref!) | Never misses newly added items |
| **No Duplicates (ID / SKU / Invoice)** | `Custom` | `=COUNTIF($C$2:$C$500, C2)=1` | Double-entered invoices / SKUs |
| **No Leading/Trailing Spaces** | `Custom` | `=LEN(C2)=LEN(TRIM(C2))` | Breaks `XLOOKUP`/`SUMIFS` joins |
| **Exact 14-digit National ID (Text)** | `Custom` | `=AND(ISTEXT(C2), LEN(C2)=14, ISNUMBER(--C2))` | Stops `E+` & short/alpha IDs |
| **No Future Dates** | `Custom` | `=AND(ISNUMBER(C2), C2<=TODAY())` | Future-dated expenses/sales |
| **Working Days Only (Mon–Fri)** | `Custom` | `=WEEKDAY(C2,2)<=5` | Weekend scheduling mistakes |
| **Positive Currency Amount** | `Decimal` | `Between 0.01 and 10000000` | Negative typos / zero lines |
| **Basic Email Format Check** | `Custom` | `=AND(ISNUMBER(FIND("@",C2)), ISNUMBER(FIND(".",C2,FIND("@",C2))), ISERROR(FIND(" ",C2)))` | Spaces / missing `@` |
| **Block Edit Unless Prior Col Filled** | `Custom` | `=LEN($B2)>0` *(Uncheck "Ignore blank"!)* | Skipped mandatory order ID |

> **CRITICAL LIMITATION:** Data Validation **does NOT fire when a user uses `Ctrl+V` Paste!** Always pair strict sheets with:
> 1. **`Data > Data Validation > Circle Invalid Data`** audit button during QC, OR
> 2. A live **Audit Flag column** (`=IF(COUNTIF(SKU, A2)>1, "DUP!", "")`) with red Conditional Formatting, OR
> 3. Submit-time VBA validation inside `modCRUDAndSearch.bas`.

**Sources:** *Excel Custom Data Validation (Use formulas to check for text, numbers & length)* (Leila Gharani — `349,534` views, https://www.youtube.com/watch?v=bDXQy60BcT4); *Create SMART Drop Down Lists in Excel* (`1,106,373` views, https://www.youtube.com/watch?v=FRiFfKb_B_A).

---

## 2. Cascading (Dependent) Dropdown Lists — 2 Methods

**Sources:** *Create Multiple Dependent Drop-Down Lists in Excel (on Every Row)* (Leila Gharani — `2,053,548` views, https://www.youtube.com/watch?v=7mo4COng7Sg); *How to Create a Dependent Drop Down List in Excel* (Kevin Stratvert — `746,367` views, https://www.youtube.com/watch?v=FGOeHbv0L2g); *Extract UNIQUE Items for Dynamic Data Validation* (`581,699` views, https://www.youtube.com/watch?v=7fYlWeMQ6L8); *Create Dynamic and Searchable Excel Drop-Down Lists* (MyOnlineTrainingHub — `172,414` views, https://www.youtube.com/watch?v=vssXLfB3XMk).

### Method A — Excel 365 Dynamic Array Spill (Recommended — Works With Spaces & Arabic!)
Suppose `tbl_Products` has `Category` and `ProductName`. No `INDIRECT` volatility, works seamlessly with **Arabic text & spaces**!
1. On `Calc_Lists`, generate unique Categories (`A2`):
   ```excel
   =SORT(UNIQUE(tbl_Products[Category]))
   ```
2. On **Parent Dropdown** (`Form!D6`), set `List` Source = **`=Calc_Lists!$A$2#`** (hash `#` = dynamic spill!).
3. For a **single-form** Child Dropdown, put in `Calc_Lists!B2`:
   ```excel
   =SORT(FILTER(tbl_Products[ProductName], tbl_Products[Category]=Form!$D$6, ""))
   ```
   Set **Child Dropdown** (`Form!D8`) `List` Source = **`=Calc_Lists!$B$2#`**.
4. For **multi-row tables**, place `=TRANSPOSE(SORT(FILTER(...)))` on a helper sheet per row `r` (e.g., `Calc_Lists!C2`), and set Child Validation Source to `=Calc_Lists!C2#` (drag down!). *(Note: Excel 365 also supports **searchable autocomplete dropdowns** automatically when typing inside validated cells!)*

### Method B — Classic `INDIRECT` (Legacy Excel 2016/2019 — No Spaces!)
1. Create one Named Range per Category (`Electronics`, `Furniture` — **NO spaces, NO hyphens, NO leading digits!**).
2. Set Child Validation `List` Source = **`=INDIRECT(SUBSTITUTE($D6," ","_"))`**.
- **Guard:** `INDIRECT` is volatile (recalculates on every keystroke) and fails on Arabic/special characters if Named Ranges aren't strictly sanitized — prefer **Method A** on M365!

### Auto-Clearing Stale Child Value When Parent Changes (Tiny VBA)
```vba
' Paste inside Form worksheet module (NOT standard .bas)
Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Me.Range("D6")) Is Nothing Then
        Application.EnableEvents = False
        Me.Range("D8").ClearContents ' Reset stale child item immediately
        Application.EnableEvents = True
    End If
End Sub
```

---

## 3. Automatic Non-Volatile Timestamps (`CreatedAt` / `UpdatedAt`)

**NEVER** use `=TODAY()` or `=NOW()` for transaction timestamps — they recalculate every time you open the workbook and **destroy historical audit dates!**

### Pattern 1 — No-VBA Iterative Formula Timestamp (Use Carefully)
1. `File > Options > Formulas > Enable iterative calculation` (Max Iterations `1`).
2. In `D2` (`Timestamp`, watching input cell `B2`):
   ```excel
   =IF(B2="", "", IF(D2="", NOW(), D2))
   ```
- *Caveat:* Workbook-level iterative calculation can hide real circular-reference bugs — prefer **Pattern 2 (VBA)** on mission-critical ledgers!

### Pattern 2 — Reliable VBA `Worksheet_Change` Timestamp (Recommended!)
```vba
' Paste inside Transactions worksheet module
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim rng As Range, cell As Range
    On Error GoTo CleanExit
    Set rng = Intersect(Target, Me.Columns("B")) ' Watch SKU / Name column
    If rng Is Nothing Then Exit Sub

    Application.EnableEvents = False
    For Each cell In rng.Cells
        If cell.Row > 1 Then
            If Len(Trim$(CStr(cell.Value))) = 0 Then
                Me.Cells(cell.Row, "G").ClearContents
            ElseIf IsEmpty(Me.Cells(cell.Row, "G").Value) Then
                Me.Cells(cell.Row, "G").Value = Now
                Me.Cells(cell.Row, "G").NumberFormat = "yyyy-mm-dd hh:mm:ss"
            End If
        End If
    Next cell
CleanExit:
    Application.EnableEvents = True
End Sub
```

---

## 4. Barcode & QR Code Scanner Workflows (USB / Phone)

**Sources:** *How to Create Barcodes in Excel (The Simple Way)* (EasyClick Academy — `2,091,204` views, https://www.youtube.com/watch?v=oOLDS5vo79I); *How to create barcodes in Excel that WORK!* (Leila Gharani — `699,394` views, https://www.youtube.com/watch?v=vBR1oRIED_E); *Excel POS With Barcode Scanner: Scan Items With Your Phone* (Excel For Freelancers — `192,221` views, https://www.youtube.com/watch?v=FMq9OYMviq8); *How to Create a Physical Inventory Worksheet With Barcodes & Pictures* (`178,062` views, https://www.youtube.com/watch?v=4hZUTWnMWaE); *Create Bulk QR Codes in Excel* (Leila Gharani — `88,284` views, https://www.youtube.com/watch?v=4eeSlyGwUzg).

### Scanning INTO Excel (USB HID / Bluetooth Keyboard Mode)
1. Format the **`Barcode / Scan`** column strictly as **`Text` (`@`)** (EAN-13 / UPC codes lose leading zeros otherwise!).
2. Configure the scanner's hardware suffix as **`Enter` (`CR`)** (moves down row) or **`Tab`** (moves to `Qty` cell!).
3. Auto-populate Product Name & Unit Price with `XLOOKUP`:
   ```excel
   =IF(B2="","", XLOOKUP(B2, tbl_Products[Barcode], tbl_Products[ProductName], "UNKNOWN SKU"))
   ```
4. Pair with **Conditional Formatting**: highlight `"UNKNOWN SKU"` in red `#FEE2E2` / `#991B1B` so warehouse staff catch unregistered items immediately!
5. **Quick Scan-to-Increment** (`VBA`): in `Worksheet_Change` watching scan cell `B2`, search `tbl_Inventory[Barcode]` — if found, increment `Qty` by `+1` and reset `B2` active + clear for rapid-fire beep scanning!

### Generating Printable Barcodes (Code 39 — Zero Paid Add-In)
1. Install free **Libre Barcode 39** or **Code 39** font (`IDAutomationHC39M`).
2. Wrap SKU inside asterisks `*` (mandatory start/stop delimiters!):
   ```excel
   ="*" & A2 & "*"
   ```
3. Apply Code 39 font (`24–36 pt`), print at **100% scale**, high contrast **black `#000000` on white `#FFFFFF`** (never tinted backgrounds — laser scanners fail on low contrast!).
4. For **QR Codes** on modern M365 Excel: use **`=IMAGE("https://api.qrserver.com/v1/create-qr-code/?size=150x150&data=" & ENCODEURL(A2))`** (only for non-sensitive public IDs/URLs — NEVER send passwords or PII to external QR APIs!).

---

## 5. `Combo Box` Form Control vs `Data Validation` vs ActiveX

*Distilled from Fathy Kasim Ep 14 (`XP2AYYUD1ao`) & MyOnlineTrainingHub (`2YEXzHIy_l8`).*

| Feature | `Data Validation` List | **Form Control `Combo Box`** | ActiveX `Combo Box` |
| :--- | :--- | :--- | :--- |
| **Visible arrow always shown?** | Only when cell selected | ✅ Always visible (app-like UX!) | ✅ Always visible |
| **Font size / visual sizing** | Tiny (ignores zoom sometimes) | Fixed control height | Fully customizable |
| **Returns what to linked cell?** | Selected **text** | **1-based row index** → wrap in `=INDEX(list, linkCell)`! | Text value |
| **Mac / Excel Web / Stability** | ✅ Universal | ✅ Mac-safe, zero crashes | ❌ Windows-only, DPI bugs |
| **Macro Reset / Change trigger** | `Worksheet_Change` | Assign macro directly to control | VBA events (`_Change`) |

- **Rule of Thumb:** Use **`Data Validation` + `#` spill** inside data tables and modern M365 forms (built-in autocomplete!). Use **Form Control `Combo Box`** on executive dashboard filter bars where an always-visible selector boosts discoverability. Avoid **ActiveX** unless strictly Windows-only internal tools.

---

## 6. Classic `OFFSET` Cascading Dropdown + Dynamic `HYPERLINK` Navigation

*Distilled from Fathy Kasim Ep 3 (`D3lMLGmFJmY`) & Ep 10 (`A-Rt69Jy0gY`).*
- **`OFFSET`-based expanding validation** (sorted contiguous table):
  ```excel
  =OFFSET($B$2, MATCH($D$6,$A$2:$A$500,0)-1, 0, COUNTIF($A$2:$A$500,$D$6), 1)
  ```
  *Guard:* Source table **must be sorted by Parent column** so child values stay contiguous!
- **Dynamic `HYPERLINK` workbook navigation** (zero VBA needed!):
  ```excel
  =HYPERLINK("#'"&C5&"'!A1", "Open " & C5 & " ↗")
  =HYPERLINK("#'Transactions'!A" & (MATCH(B10,Transactions!A:A,0)), "Jump to Row")
  =HYPERLINK("mailto:"&E5&"?subject="&ENCODEURL("Invoice "&A5), "Send Email")
  ```
  *Always wrap sheet names containing spaces or Arabic inside single quotes: `#'اسم الورقة'!A1`!*

---

## 7. Arabic HR Attendance & Payroll Pattern (`حضور وانصراف`) + `DATEDIF` Traps

*Distilled from Fathy Kasim Ep 9 (`3jxdhx-zmCY`) & Ep 12 (`C1wHjwjO588`) — live on `HR_Attendance_AR`.*
- **Gulf Fri–Sat weekend working days:** `=NETWORKDAYS.INTL(StartDate, EndDate, 7, tblHolidays[Date])` *(code **`7`** = Fri–Sat; **`1`** = Sat–Sun; **`11`** = Sun only)*.
- **Overnight shift hours:** `=MOD(CheckOut - CheckIn, 1) * 24` *(handles `22:00 → 06:00` cleanly without `#NUM!` / negative time!)*.
- **Standard Arabic Attendance Codes:** `ح` حاضر (Green), `غ` غياب (Red), `ت` تأخير (`0.5` deduction, Amber), `إ` إجازة (Blue), `ع` عطلة أسبوعية (Gray).
- **`DATEDIF` Critical Bug Warning:** Microsoft does **not** recommend `"MD"` (can return **negative** days on leap/month-end boundaries like `Jan 31 → Mar 1`!). Use `"Y"` for exact years, `"YM"` for remaining months, and compute days via `=EndDate - EDATE(StartDate, DATEDIF(StartDate,EndDate,"M"))`.
