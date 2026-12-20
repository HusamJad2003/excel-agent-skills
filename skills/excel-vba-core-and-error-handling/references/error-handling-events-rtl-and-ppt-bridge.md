# Error Handling, Events, Arabic/Unicode RTL & PowerPoint Bridge

Complete reference for structured **error logging**, safe **Workbook/Worksheet events**, **pure-ASCII / `ChrW` / `ADODB.Stream` UTF-8** Arabic engineering, and the **Excel-to-PowerPoint VBA automation bridge**.

---

## 1. Structured Error Handling Standard (`On Error GoTo`)

| Pattern | Verdict | Rule |
| :--- | :--- | :--- |
| **`On Error GoTo ErrHandler`** + **`CleanExit:`** | **MANDATORY** | Always restores `EnterFastMode` state, logs to `SysErrorLog`, and resets `Err` cleanly. |
| Narrow **`On Error Resume Next`** (1–3 lookup lines) -> **`On Error GoTo 0`** | **Allowed only inside helpers** | Used strictly for expected absence checks (e.g., `SafeWorksheet`, `SafeListObject`). |
| Bare `On Error Resume Next` at top of a macro | **NEVER** | Silently swallows divide-by-zero, missing sheets, and corrupted financial writes! |

### Forcing an Error Test Before Shipping
Temporarily insert `Err.Raise 9999, "SmokeTest", "Forced failure test"` inside a copy of a batch macro:
1. Confirm `SysErrorLog` receives a timestamped row (`Timestamp`, `User`, `Procedure`, `ErrNumber`, `Description`, `Context`, `Workbook`).
2. Confirm Excel **`ScreenUpdating`**, **`Calculation = Automatic`**, **`EnableEvents = True`**, and **`Cursor = Default`** are ALL restored immediately afterward.
3. Remove the forced error line and run `Debug > Compile VBAProject`.

---

## 2. Workbook & Worksheet Event Architecture

Place event code inside **`ThisWorkbook`** (workbook events) or the target **Sheet object** (e.g., `Sheet1 (Transactions)`) — **never** inside standard `.bas` modules!

### `ThisWorkbook` Safe Lifecycle Events
```vb
Option Explicit

Private Sub Workbook_Open()
    ' Ensure log sheet exists and open cleanly in app mode if configured.
    EnsureLogSheet ERROR_LOG_SHEET, Me
    ' Optional kiosk entry (only when ready for end-users!):
    ' EnterCompanyKioskMode targetSheetName:="Home", hideRibbon:=True, hideFormulaBar:=True
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' CRITICAL: ALWAYS restore Excel chrome & speed state before closing!
    On Error Resume Next
    ExitCompanyKioskMode restoreGridlinesOnActive:=False
    ResetExcelStateEmergency
    On Error GoTo 0
End Sub
```

### `Worksheet_Change` — Recursion-Safe Pattern
**TRAP:** Modifying a cell inside `Worksheet_Change` without turning off `Application.EnableEvents` triggers an **infinite recursion crash**!

```vb
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    Const PROC_NAME As String = "Sheet_Transactions.Worksheet_Change"
    Dim watched As Range
    Dim cell As Range

    On Error GoTo ErrHandler
    ' Watch ONLY Column B (Item Input) from row 2 downward; skip header!
    Set watched = Intersect(Target, Me.Range("B2:B10000"))
    If watched Is Nothing Then Exit Sub

    ' Guard multi-cell paste & prevent re-entrancy loop
    Application.EnableEvents = False

    For Each cell In watched.Cells
        If Len(Trim$(CStr(cell.Value2))) > 0 Then
            ' Write static timestamp into Column A only if blank
            If Len(Trim$(CStr(Me.Cells(cell.Row, 1).Value2))) = 0 Then
                Me.Cells(cell.Row, 1).Value2 = Now
                Me.Cells(cell.Row, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
            End If
        End If
    Next cell

CleanExit:
    Application.EnableEvents = True
    Exit Sub

ErrHandler:
    LogError PROC_NAME, Err.Number, Err.Description, Target.Address
    Resume CleanExit
End Sub
```

**Note on `Worksheet_SelectionChange`:** Never do heavy formulas or sheet redraws inside `SelectionChange` — it fires on every single arrow key press and makes Excel feel sluggish!

---

## 3. Arabic & Unicode Safety in VBA (Zero Mojibake!)

The Windows VBA Editor (VBE) stores string literals using the **local ANSI codepage** (e.g., Windows-1252 on English PCs). Typing literal Arabic text inside a `.bas` module **turns into `?????` question marks** when shared with colleagues on English, French, or German Windows!

### Mandatory 4-Layer Unicode Protocol
1. **Pure-ASCII `.bas` Files:** Never hardcode raw Arabic/CJK literals inside `.bas` files. Keep all module names, procedure names, comments, and control IDs (`txtSearch`, `btnSave`) pure ASCII.
2. **Dynamic `ChrW` Builder (`modCompanyUI.BuildUnicodeText`):**
   - Look up Unicode code points (hex) once via Python (`[hex(ord(c)) for c in "مرحبا"]`) and emit them with `ChrW`:
   ```vb
   ' Example: Builds Arabic word "مرحبا" (U+0645 U+0631 U+062D U+0628 U+0627) safely on ANY Windows locale
   Dim greeting As String
   greeting = BuildUnicodeText(&H645, &H631, &H62D, &H628, &H627)
   ```
   - **Better for large UI translations:** Keep a hidden **`i18n`** worksheet table (`Key | EN | AR | FR`)! Worksheet cells are native **UTF-16 Unicode** on every OS, so translators edit cells directly with zero code changes!
3. **Arabic/UTF-8 Text & CSV File I/O (`ADODB.Stream`):**
   - Legacy `Open path For Output As #1` corrupts Arabic into `?` on non-Arabic codepages!
   - Always use late-bound **`ADODB.Stream`** (`Charset = "utf-8"`), implemented ready-to-use in **`modCRUDAndSearch.WriteArrayUTF8CSV`**.
   - **BOM Note:** `ADODB.Stream` emits a UTF-8 **BOM (`EF BB BF`)** by default — **ideal for double-clicking CSVs inside Windows Excel** so Arabic renders cleanly without garbling! If exporting for strict Linux/Odoo/JSON parsers that reject BOM, strip the first 3 bytes using a secondary `adTypeBinary` stream (`stm.Position = 3`).
4. **Native Worksheet RTL Mirroring:**
   - Call **`ApplySheetDirectionRTL ws, True`** (`ws.DisplayRightToLeft = True`) — flips column `A` to the **right** natively.
   - Mirror sidebar anchor shapes via **`MirrorSidebarShapesForRTL`**.
   - **NEVER** reverse Arabic strings (`StrReverse(text)`) — Excel & UserForms handle Unicode BiDi shaping natively!

### Reading UTF-8 Files into VBA Safely
```vb
Public Function ReadUTF8File(ByVal filePath As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2            ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile filePath
    ReadUTF8File = stm.ReadText(-1) ' adReadAll
    stm.Close
    Set stm = Nothing
End Function
```

---

## 4. Automating PowerPoint Reports from Excel VBA

Preserved 100% from prior craft (*Automate powerpoint from excel using vba* — Nodes Automations, `IDEA-0198`; *How To Automate Powerpoint Creation With Excel VBA* — Tiger Spreadsheet Solutions, `IDEA-0226`).

### Architecture Setup Checklist
1. **Enable Reference (Early-Bound Option):**
   - In Excel VBE (`Alt + F11`) -> **`Tools > References`** -> check **`Microsoft PowerPoint Object Library`** (e.g., `16.0`). *(Or use late binding `CreateObject("PowerPoint.Application")` for multi-version PCs so zero `MISSING:` reference occurs!)*
2. **Name Dynamic PowerPoint Shapes with Leading `.`:**
   - In PowerPoint, press **`Alt + F10`** (`Home > Editing > Select > Selection Pane`).
   - Rename every target placeholder shape with a **leading period `.`**, e.g.: `.ReportTitle`, `.TotalSalesKPI`, `.SalesTable1`, `.SalesChart1`. This cleanly separates macro-bound inputs from static decorative shapes!
3. **Create 3 Excel Mapping Tables:**
   - **`tblMapText`:** `SlideIndex | ShapeName | SourceSheet | CellAddress | FormatPattern`
   - **`tblMapTables`:** `SlideIndex | ShapeName | SourceSheet | RangeAddress`
   - **`tblMapCharts`:** `SlideIndex | ShapeName | SourceSheet | ChartName`
4. **Save `.pptx` Template Path in `Settings`** and export both updated **`.pptx`** AND companion **`.pdf`**.

### Copy-Ready Late-Bound Excel -> PowerPoint Updater
```vb
Option Explicit

Public Sub ExportDashboardToPowerPoint(ByVal templatePath As String, _
                                       ByVal outputPptx As String, _
                                       ByVal outputPdf As String, _
                                       ByVal wsSales As Worksheet)
    Const PROC_NAME As String = "ExportDashboardToPowerPoint"
    Dim pptApp As Object
    Dim pptPres As Object
    Dim sld As Object
    Dim shp As Object
    Dim chartObj As ChartObject
    Dim openedNewApp As Boolean

    On Error GoTo ErrHandler
    If wsSales Is Nothing Or Len(Dir$(templatePath)) = 0 Then Exit Sub

    EnterFastMode "Generating PowerPoint deck...", disableCalculation:=False

    On Error Resume Next
    Set pptApp = GetObject(, "PowerPoint.Application")
    On Error GoTo ErrHandler
    If pptApp Is Nothing Then
        Set pptApp = CreateObject("PowerPoint.Application")
        openedNewApp = True
    End If
    pptApp.Visible = True

    Set pptPres = pptApp.Presentations.Open(templatePath, WithWindow:=True)

    ' Example mapping update: Slide 1 -> ".ReportTitle" & ".SalesChart1"
    For Each sld In pptPres.Slides
        For Each shp In sld.Shapes
            If shp.Name = ".ReportTitle" Then
                shp.TextFrame.TextRange.Text = CStr(wsSales.Range("B2").Value2)
            ElseIf shp.Name = ".SalesChart1" Then
                Set chartObj = wsSales.ChartObjects("ChartSalesMain")
                chartObj.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
                sld.Shapes.Paste
                With sld.Shapes(sld.Shapes.Count)
                    .Left = shp.Left
                    .Top = shp.Top
                    .Width = shp.Width
                    .Height = shp.Height
                End With
                shp.Delete
            End If
        Next shp
    Next sld

    pptPres.SaveCopyAs outputPptx
    pptPres.ExportAsFixedFormat outputPdf, 2 ' ppFixedFormatTypePDF = 2

CleanExit:
    On Error Resume Next
    If Not pptPres Is Nothing Then pptPres.Close
    If openedNewApp And Not pptApp Is Nothing Then pptApp.Quit
    Set pptPres = Nothing
    Set pptApp = Nothing
    On Error GoTo 0
    ExitFastMode
    Exit Sub

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, outputPptx
    Resume CleanExit
End Sub
```

**Guardrails:** Never leave default shape names (`TextBox 1`), never mismatch Excel mapping table names with PowerPoint Selection Pane names, and always close/quit only objects *you* spawned (`openedNewApp`) in `CleanExit:`.

> **Cross-Reference:** For native PowerPoint `.pptm` Ribbon macros & micro-interactions, see sibling repo skill **`ppt-vba-macros-and-micro-interactions`** (Skill #27 in `powerpoint-agent-skills`).

---

## 5. Real Catalog Video References
- **VBA 1-Click Invoice PDF:** *Automate Invoices in Excel (1-Click Export as PDF)* — Kenji Explains (`15.2 min`, `374,025 views`): https://www.youtube.com/watch?v=vbu4YOpE7QQ
- **Auto-Fill PDF Forms from Excel:** *Auto Fill PDF Forms From Excel In 1 Click (No More Manual Typing) [Free Download]* — Excel For Freelancers (`42.7 min`, `697,160 views`): https://www.youtube.com/watch?v=uU55FCbPHCI
- **Bulk Customer Statement PDFs:** *Customer Statement In Excel: Auto-Create PDFs & Email In Bulk [Free Download]* — Excel For Freelancers (`62.6 min`, `137,022 views`): https://www.youtube.com/watch?v=_hJuE-VKu7A
- **Insert & Auto-Size Images VBA:** *Insert Picture In Excel VBA: Auto Size & Position Images [Free Download]* — Excel For Freelancers (`28.5 min`): https://www.youtube.com/watch?v=FtQg4zBPvcw
- **Dynamic Color Picker VBA:** *Color Picker In Excel VBA: Recolor Dashboards, Charts & UserForms [Free Download]* — Excel For Freelancers (`25.4 min`): https://www.youtube.com/watch?v=rN_3eWxk_bs
