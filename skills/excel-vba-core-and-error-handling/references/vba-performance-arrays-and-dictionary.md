# VBA Performance, `Variant` Arrays, `Dictionary` & Debugging

Production VBA engineering patterns designed for **100x+ faster execution**, zero screen flicker, modular `.bas` architecture, and disciplined debugging. Directly paired with reusable template **`templates/vba_modules/modErrorAndSpeed.bas`**.

---

## 1. Golden Rules & Modular `.bas` Architecture

Always place **`Option Explicit`** at line 1 of every module (`Alt + F11 > Tools > Options > Editor > Require Variable Declaration` turns this ON permanently for new modules).

### Recommended Module Layout (Every `.xlsm` App)
| Module | Responsibility |
| :--- | :--- |
| `modErrorAndSpeed.bas` | Speed state guard (`EnterFastMode` / `ExitFastMode`), `SysErrorLog` writer, `SafeWorksheet`, `SafeListObject`, `SafeGetRangeValue2D`. |
| `modCompanyUI.bas` | Kiosk mode enter/exit, **single shared `NavigateToSheet`**, active sidebar highlighter, `xlSheetVeryHidden` roles, RTL & `ChrW` builders. |
| `modCRUDAndSearch.bas` | `ListObject` Create/Read/Update/Delete, bulk live search array, `ADODB.Stream` UTF-8 CSV writer. |
| `modExportPDF.bas` | Sanitized timestamped A4/Letter 1-page PDF export, receipt range export, multi-sheet export + mandatory Ungroup. |
| `modConfig.bas` *(app-specific)* | `Public Const` sheet names, table names, column indices, brand RGB tokens (zero magic strings in logic!). |
| `modBusinessLogic.bas` *(app-specific)* | Pure calculations, reports, reconciliation, and batch transforms using `Variant` arrays & `Dictionary`. |

### Type Hygiene Rules
- Use **`Long`** (not `Integer`) for row counters — `Integer` maxes out at **`32,767`** and crashes on row `32,768` with **Runtime Error 6 (Overflow)**! Excel supports `1,048,576` rows.
- Use **`Double`** or **`Currency`** for financial amounts (`Currency` avoids binary floating-point rounding drift like `0.1 + 0.2 = 0.30000000000000004`, exact to 4 decimal places!).
- Use **`CountLarge`** (not `.Count`) on ranges (`rng.Cells.CountLarge = 1`), since `.Count` overflows past 2.1 billion cells.
- Prefer **`.Value2`** over `.Value` when bulk-reading/writing numeric or date arrays (skips `Currency`/`Date` COM marshaling overhead — noticeably faster!).
- Qualify every object reference explicitly (`wb.Worksheets("Sales").Range("A1")`), **never** rely on bare `Range("A1")` or `Select`/`Activate` chains.

---

## 2. Production Speed-State Guard (Nest-Safe!)

Standard beginner code flips `Application.ScreenUpdating = True` inside nested helper functions, causing flicker and broken state recovery. Our **`modErrorAndSpeed.bas`** tracks nesting depth (`mStateDepth`) and captures prior state **once**:

```vb
Public Sub RebuildMonthlySummary()
    Const PROC_NAME As String = "modBusinessLogic.RebuildMonthlySummary"
    On Error GoTo ErrHandler

    EnterFastMode "Rebuilding summary...", disableCalculation:=True, showWaitCursor:=True

    ' --- Bulk Variant array work goes here ---
    BuildSummaryArrays ThisWorkbook

CleanExit:
    ExitFastMode   ' Restores ScreenUpdating, Calculation, EnableEvents, DisplayAlerts, Cursor
    Exit Sub

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, "Monthly rebuild"
    Resume CleanExit
End Sub
```

**Emergency Reset:** If you press `Stop` (`Reset`) mid-debug while `ScreenUpdating = False`, run `ResetExcelStateEmergency` in the **Immediate Window (`Ctrl + G`)** to instantly restore Excel UI!

---

## 3. `Variant` 2D Array Bulk I/O (100x+ Faster than Cell Loops)

Reading/writing **50,000 rows cell-by-cell** hits the COM Excel bridge **100,000+ times** (~15–45 seconds). Loading into a `Variant` 2D array processes the same data in memory in **~0.08–0.25 seconds**!

```vb
Option Explicit

' Example: Compute Net Amount = Qty * UnitPrice * (1 - Discount) in bulk
Public Sub CalculateNetAmountsBulk(ByVal ws As Worksheet, ByVal lastRow As Long)
    Const PROC_NAME As String = "CalculateNetAmountsBulk"
    Dim dataArr As Variant
    Dim outArr() As Variant
    Dim r As Long
    Dim qty As Double, price As Double, disc As Double

    On Error GoTo ErrHandler
    If ws Is Nothing Or lastRow < 2 Then Exit Sub

    EnterFastMode "Calculating net amounts..."

    ' Single COM read (Columns C=Qty, D=UnitPrice, E=Discount%)
    dataArr = SafeGetRangeValue2D(ws.Range("C2:E" & lastRow))
    ReDim outArr(1 To UBound(dataArr, 1), 1 To 1)

    For r = 1 To UBound(dataArr, 1)
        If IsNumeric(dataArr(r, 1)) And IsNumeric(dataArr(r, 2)) Then
            qty = CDbl(dataArr(r, 1))
            price = CDbl(dataArr(r, 2))
            disc = IIf(IsNumeric(dataArr(r, 3)), CDbl(dataArr(r, 3)), 0#)
            outArr(r, 1) = Round(qty * price * (1# - disc), 2)
        Else
            outArr(r, 1) = 0#
        End If
    Next r

    ' Single COM write to Column F (Net Amount)
    ws.Range("F2").Resize(UBound(outArr, 1), 1).Value2 = outArr

CleanExit:
    ExitFastMode
    Exit Sub

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, "Rows=" & CStr(lastRow)
    Resume CleanExit
End Sub
```

### Single-Cell Array Trap & Fix
Calling `rng.Value2` on a **1-cell Range** returns a **scalar** (NOT a `1 To 1, 1 To 1` array!), crashing `UBound(arr, 1)` with **Error 13 (Type mismatch)**. Always read through **`SafeGetRangeValue2D(rng)`** from `modErrorAndSpeed.bas`!

### Memory & `Preserve` Warning
- **Never** do `ReDim Preserve outArr(1 To n + 1)` inside a 100,000-row loop (`O(n^2)`!).
- Pre-allocate `ReDim outArr(1 To UBound(src, 1), 1 To numCols)`, maintain `outCount`, and trim **once** at the end or write `Resize(outCount, numCols)`.

---

## 4. Late-Bound `Scripting.Dictionary` Lookups & Grouping

Late binding via `CreateObject("Scripting.Dictionary")` requires **zero `Tools > References`** (prevents `MISSING:` reference errors on client PCs!).

> **Cross-Platform Note:** `Scripting.Dictionary` is Windows-only (`ActiveX`). If a workbook MUST run on **macOS Excel**, swap to VBA `Collection` (no `.Exists`, wrap key check) or a pure-VBA dictionary class.

```vb
' Fast O(1) aggregation: Total Sales per Customer (case-insensitive, Unicode-safe)
Public Function SumByKeyBulk(ByVal keyRange As Range, ByVal valRange As Range) As Object
    Dim keysArr As Variant
    Dim valsArr As Variant
    Dim dict As Object
    Dim r As Long
    Dim k As String
    Dim amt As Double

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1 ' vbTextCompare (case-insensitive; use 0 for vbBinaryCompare)

    keysArr = SafeGetRangeValue2D(keyRange)
    valsArr = SafeGetRangeValue2D(valRange)

    For r = 1 To UBound(keysArr, 1)
        If Not IsError(keysArr(r, 1)) And Not IsError(valsArr(r, 1)) Then
            k = Trim$(CStr(keysArr(r, 1)))
            If Len(k) > 0 And IsNumeric(valsArr(r, 1)) Then
                amt = CDbl(valsArr(r, 1))
                If dict.Exists(k) Then
                    dict(k) = dict(k) + amt
                Else
                    dict.Add k, amt
                End If
            End If
        End If
    Next r

    Set SumByKeyBulk = dict
End Function

' Write Dictionary back to worksheet in ONE bulk 2D write
Public Sub WriteDictionaryToSheet(ByVal dict As Object, ByVal topLeft As Range)
    Dim outArr() As Variant
    Dim ks As Variant
    Dim i As Long

    If dict Is Nothing Or dict.Count = 0 Then Exit Sub
    ReDim outArr(1 To dict.Count, 1 To 2)
    ks = dict.Keys

    For i = 0 To dict.Count - 1
        outArr(i + 1, 1) = ks(i)
        outArr(i + 1, 2) = dict(ks(i))
    Next i

    topLeft.Resize(dict.Count, 2).Value2 = outArr
End Sub
```

### Benchmark Reference (50,000 Rows, Typical Desktop Excel)
| Pattern | Approx. Runtime | Notes |
| :--- | :--- | :--- |
| Cell-by-cell loop (`Cells(r, c)`) with `ScreenUpdating = True` | ~45–120 s | Never ship in production. |
| Cell-by-cell loop with `EnterFastMode` | ~6–15 s | Better, still COM-bound. |
| **`Variant` 2D Array + `EnterFastMode`** | **~0.10–0.30 s** | **100x–400x speedup**, clean memory pattern. |
| `Variant` Array + `Scripting.Dictionary` join (vs `WorksheetFunction.VLookup` loop) | **~0.20–0.60 s** | Replaces slow nested scans cleanly. |

---

## 5. VBE Debugging Mastery (`Alt + F11`)

| Shortcut / Pane | Exact Use |
| :--- | :--- |
| **`Debug > Compile VBAProject`** | **Mandatory before every release!** Catches missing variables, typos, & signature mismatches statically. |
| **`F8`** (`Step Into`) | Executes **one line** at a time — watch cursor jump through `If`/`For`/`ErrHandler`. |
| **`Shift + F8`** (`Step Over`) | Runs a tested helper call without stepping inside every line. |
| **`F9`** (`Toggle Breakpoint`) | Stops execution on a red-highlighted line. Combine with right-click -> *Watch* condition. |
| **`Ctrl + G`** (`Immediate Window`) | Inspect live values (`? ws.Name`, `? UBound(arr,1)`), test expressions, or run `ResetExcelStateEmergency`. |
| **`View > Locals Window`** | Shows **every local variable**, object property, and array index tree live during break mode! |
| **`View > Watch Window`** | Add conditional break watches (e.g., break when `r = 500` or `amt < 0`). |
| **`Call Stack` (`Ctrl + L`)** | Shows exact nested procedure chain when paused inside an error. |

### Single Shared Parameterized Navigation Macro (Preserved Craft)
Preserved from *Excel Maintenance Tracker* (`IDEA-0047`): **assign ONE shared macro (`modCompanyUI.NavigateToSheet`)** to every sidebar icon/button (`nav_Home`, `nav_Dashboard`, `nav_Inventory`, etc.) — `Application.Caller` (or shape `AlternativeText`) resolves the destination tab dynamically instead of maintaining 15 duplicate `GoToSheetX` macros!

---

## 6. Real Catalog Video References
- **VBA Arrays Mastery:** *Excel VBA Arrays Explained: 1D, 2D & Dynamic Arrays + Cheat Sheet [Free Download]* — Excel For Freelancers (`29.1 min`): https://www.youtube.com/watch?v=IHNaBJPdNdo
- **Error Handling (Arabic):** *برمجة الإكسل - الدرس 11 - التعامل مع الأخطاء VBA Error Handling* — ALMUNTHIR SAFFAN (`8.2 min`, `41,138 views`): https://www.youtube.com/watch?v=QOInHz7Sm6o
- **Error Handling (English):** *VBA Error Handling For Beginners: On Error GoTo vs Resume Next [Free Download]* — Excel For Freelancers (`19.6 min`): https://www.youtube.com/watch?v=NdZAIrRRQK8
- **TrumpExcel VBA Errors:** *Free Excel VBA Course #22 - Error Handling in VBA (On Error Goto/Resume)* — TrumpExcel (`18.0 min`): https://www.youtube.com/watch?v=2Ub9HDNVAbk
- **VBA Understanding Errors:** *Free Excel VBA Course #6 - Understanding Errors in VBA* — TrumpExcel (`10.5 min`): https://www.youtube.com/watch?v=bzTJmkZ9x1g
