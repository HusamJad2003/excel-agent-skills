# Kiosk Mode, Role Security (`xlSheetVeryHidden`) & Safe Restore Macros

Production-grade VBA patterns for turning an `.xlsm` workbook into a full-screen **Company App Shell** with **Role-Based Access Control (RBAC)** and **zero-trap safe exit/restore**. Pairs directly with [`modCompanyUI.bas`](../../../templates/vba_modules/modCompanyUI.bas).

---

## 1. Security Honesty Disclaimer (Mandatory!)

> **Excel VBA & `xlSheetVeryHidden` are UX Role Gating — NOT Cryptographic DRM!**
> Anyone with ZIP tools can inspect `.xlsm` XML or bypass a locked VBA project. For high-sensitivity payroll, PII, or multi-tenant secrets, store authoritative data in **SQL/PostgreSQL, Dataverse, SharePoint Lists, Odoo, or Zoho Books** and treat Excel strictly as a client reporting/entry interface. For internal office workflows, `xlSheetVeryHidden` + salted hashing cleanly prevents accidental viewing and guides each role to only their tabs.

---

## 2. Full-Screen App / Kiosk Mode vs. Safe Restore

Never hide the Excel Ribbon blindly without **three simultaneous safety exits**:
1. A visible **`Restore Excel UI`** button in the sidebar (Admin/Dev only, or unlocked by keyboard shortcut **`Ctrl+Shift+U`** via `Application.OnKey`).
2. **`Workbook_BeforeClose`** restoring `DisplayFormulaBar`, `DisplayHeadings`, `DisplayWorkbookTabs`, `DisplayFullScreen`, and Ribbon state whenever the **last** workbook closes or when deactivating the app!
3. **`Workbook_Deactivate`** restoring standard Excel chrome so switching to *another* open Excel workbook never steals the user's Ribbon/Formula Bar!

### 2.1 Copy-Ready Kiosk Toggle Pattern (ASCII-Safe VBA)
```vba
Option Explicit

Public Sub SetCompanyAppMode(ByVal enableAppMode As Boolean)
    Dim prevCalc As XlCalculation
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    If enableAppMode Then
        ' Hide Excel chrome cleanly for desktop-app feel
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"
        Application.DisplayFormulaBar = False
        Application.DisplayStatusBar = True
        ActiveWindow.DisplayWorkbookTabs = False
        ActiveWindow.DisplayHeadings = False
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.DisplayHorizontalScrollBar = False
        ' Note: keep vertical scrollbar True if modules exceed 1 screen
    Else
        ' Safe FULL restore to standard Excel desktop UI
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",True)"
        Application.DisplayFormulaBar = True
        Application.DisplayStatusBar = True
        ActiveWindow.DisplayWorkbookTabs = True
        ActiveWindow.DisplayHeadings = True
        Application.DisplayFullScreen = False
        ActiveWindow.DisplayHorizontalScrollBar = True
    End If

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Debug.Print "SetCompanyAppMode error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Sub
```

### 2.2 Emergency `ThisWorkbook` Safety Net (Never Trap Users!)
```vba
' Paste inside ThisWorkbook module
Option Explicit

Private Sub Workbook_Open()
    On Error GoTo ErrHandler
    Application.OnKey "^+u", "RestoreExcelUIEmergency" ' Ctrl+Shift+U emergency restore
    Call SetCompanyAppMode(True)
    Worksheets("Home").Activate
    Exit Sub
ErrHandler:
    Call SetCompanyAppMode(False)
End Sub

Private Sub Workbook_Activate()
    On Error Resume Next
    If ThisWorkbook.Worksheets("sys_Config").Range("B1").Value = "APP_MODE" Then
        Call SetCompanyAppMode(True)
    End If
End Sub

Private Sub Workbook_Deactivate()
    ' Critical: switching to another user workbook immediately restores Ribbon!
    On Error Resume Next
    Call SetCompanyAppMode(False)
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    Application.OnKey "^+u"  ' Unbind shortcut cleanly
    Call SetCompanyAppMode(False)
End Sub
```

### 2.3 Mac Excel Compatibility Guard
`Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"` behaves inconsistently on older **Excel for Mac**. Guard with `#If Mac Then` conditional compilation:
```vba
#If Mac Then
    ' On Mac, hide formula bar/tabs/headings only; skip Excel4Macro Ribbon call
#Else
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"
#End If
```

---

## 3. Single Shared Parameterized Navigation Macro (Anti-Duplication Rule)

**Source:** *Excel Maintenance Tracker* (`IDEA-0047`, Excel For Freelancers); *Excel VBA Navigation Menu: Horizontal Tabs That Save Screen Space* (`677,109` views, https://www.youtube.com/watch?v=qxVl2vjWRUw).

**NEVER** write 12 copy-pasted subs (`GoHome`, `GoDashboard`, `GoInventory`...). Assign **ONE single macro** to every sidebar shape/button, encoding the target sheet name in `Application.Caller` (the shape's Name, e.g. `nav_Dashboard`, `nav_Inventory`, `nav_ArabicRTL`)!

```vba
Option Explicit

Public Sub NavigateFromSidebar()
    Dim shapeName As String
    Dim targetSheet As String
    Dim ws As Worksheet

    On Error GoTo ErrHandler
    shapeName = CStr(Application.Caller)
    If Left$(shapeName, 4) <> "nav_" Then Exit Sub

    targetSheet = Mid$(shapeName, 5) ' "nav_Dashboard" -> "Dashboard"
    Set ws = ThisWorkbook.Worksheets(targetSheet)

    ' Guard: block clicking hidden unauthorized sheets
    If ws.Visible <> xlSheetVisible Then
        MsgBox "Access restricted for current role.", vbExclamation, "Access Control"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    ws.Activate
    ws.Range("A1").Select
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False

    Call HighlightActiveNavButton(ws, shapeName)

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    MsgBox "Navigation failed for: " & shapeName & vbCrLf & Err.Description, vbCritical
    Resume CleanExit
End Sub

Private Sub HighlightActiveNavButton(ByVal ws As Worksheet, ByVal activeName As String)
    Dim shp As Shape
    For Each shp In ws.Shapes
        If Left$(shp.Name, 4) = "nav_" Then
            If shp.Name = activeName Then
                shp.Fill.ForeColor.RGB = RGB(24, 92, 55)       ' Active Excel Green
                shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                shp.TextFrame2.TextRange.Font.Bold = msoTrue
            Else
                shp.Fill.ForeColor.RGB = RGB(15, 23, 42)       ' Sidebar Navy
                shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(203, 213, 225)
                shp.TextFrame2.TextRange.Font.Bold = msoFalse
            End If
        End If
    Next shp
End Sub
```

**Note:** For `Application.Caller` to return the shape name (`nav_Dashboard`), always name every sidebar button shape in `Home Layout > Select > Selection Pane` (`Alt + F10` on PPT / `Home > Find & Select > Selection Pane` in Excel!) using pure ASCII (`nav_Home`, `nav_Dashboard`, `nav_DataEntry`, `nav_Inventory`).

---

## 4. Role-Based Sheet Visibility (`xlSheetVeryHidden`)

**Sources:** *Excel User Login & Security Rights: Each User Sees Only Their Sheets* (Excel For Freelancers — `368,195` views, https://www.youtube.com/watch?v=0ahYoy5L3ec); *How To Hide Excel And Show A UserForm Only: VBA Login Form* (`22,175` views, https://www.youtube.com/watch?v=cPKaq3zNmG0).

### `sys_Users` Table Layout (`tbl_Users` on `xlSheetVeryHidden` sheet)
| Username | Salt | PasswordHash | Role | AllowedSheets (comma-sep) | Lang | Active |
| :--- | :--- | :--- | :--- | :--- | :---: | :---: |
| `admin` | `A9f2x!` | `<sha256_or_fnv_hex>` | `Admin` | `ALL` | `EN` | `TRUE` |
| `ops_sara` | `K3m8q#` | `<hash>` | `DataEntry` | `Home,DataEntry,Inventory` | `AR` | `TRUE` |
| `cfo_omar` | `Z7p1v$` | `<hash>` | `Executive` | `Home,Dashboard,Accounting` | `EN` | `TRUE` |

### Safe Visibility Application (Keep At Least 1 Sheet Visible!)
Excel throws Runtime Error `1004` if you try to hide the **last visible sheet**. Always make `Home` (or `Login` splash sheet) `xlSheetVisible` **BEFORE** hiding unauthorized tabs!

```vba
Public Sub ApplyUserRoleAccess(ByVal allowedCsv As String)
    Dim ws As Worksheet
    Dim token As String
    Dim isAdmin As Boolean

    isAdmin = (UCase$(Trim$(allowedCsv)) = "ALL")

    ' Step 1: Ensure Home splash stays visible first (prevents Error 1004)
    ThisWorkbook.Worksheets("Home").Visible = xlSheetVisible

    ' Step 2: Apply xlSheetVeryHidden to unauthorized / system sheets
    For Each ws In ThisWorkbook.Worksheets
        If LCase$(Left$(ws.Name, 4)) = "sys_" Then
            ws.Visible = IIf(isAdmin And False, xlSheetVisible, xlSheetVeryHidden)
        ElseIf isAdmin Or ws.Name = "Home" Then
            ws.Visible = xlSheetVisible
        Else
            token = "," & Replace(allowedCsv, " ", "") & ","
            If InStr(1, token, "," & ws.Name & ",", vbTextCompare) > 0 Then
                ws.Visible = xlSheetVisible
            Else
                ws.Visible = xlSheetVeryHidden
            End If
        End If
    Next ws

    ThisWorkbook.Worksheets("Home").Activate
End Sub
```
- **Why `xlSheetVeryHidden` beats `xlSheetHidden`:** Normal users cannot right-click a tab and pick **Unhide…** — the sheets are invisible in the Unhide dialog and only toggleable via VBA or the VBE Properties window (`F4`).
- **Protect VBA Project:** In `Alt+F11 > Tools > VBAProject Properties > Protection`, check `Lock project for viewing` + set a strong password (remember: deters casual tampering, not forensic inspection).
- **Save-as-Close Behavior:** Before closing, always reset `ws.Visible = xlSheetVeryHidden` on all restricted sheets (leaving ONLY `Login` or `Home` visible), so reopening with **Macros Disabled** never leaks restricted tabs!

---

## 5. Runtime Compatibility & Shell Mode Decision Matrix

| Feature | `.xlsx` No-VBA | `.xlsm` Windows VBA | `.xlsm` Mac Excel | Excel for Web | Mobile / iPad |
| :--- | :---: | :---: | :---: | :---: | :---: |
| Dark Sidebar (`Ctrl+K` / `=HYPERLINK`) | YES | YES | YES | YES | YES |
| Gridlines/Headings/Formula Bar hidden | YES (saved view) | YES | YES | Partial | Partial |
| Full Ribbon Hide (`SHOW.TOOLBAR`) | NO | YES | Skip (`#If Mac`) | NO | NO |
| Shared `Application.Caller` nav macro | NO | YES | YES | NO | NO |
| `xlSheetVeryHidden` RBAC login | NO (static only) | YES | YES | NO | NO |
| UserForm Splash / Login modal | NO | YES | Limited (no ActiveX) | NO | NO |
| `customUI14.xml` branded Ribbon tab | NO | YES (best!) | Limited | NO | NO |

**Recommendation:** If **even 10%** of users open the file on Web/Mac/Mobile, ship the **No-VBA `Ctrl+K` App Shell** (`.xlsx`) — or maintain a Desktop `.xlsm` admin client connected to a shared clean data source.

---

## 6. Real Reference Sources
- Excel For Freelancers — *Excel User Login & Security Rights: Each User Sees Only Their Sheets* (`368,195` views): https://www.youtube.com/watch?v=0ahYoy5L3ec
- Excel For Freelancers — *Excel POS System From Scratch: Multi-User Login & Printed Receipts* (`31,896` views): https://www.youtube.com/watch?v=C6U4Pu2BK04
- Excel For Freelancers — *How To Hide Excel And Show A UserForm Only: VBA Login Form* (`22,175` views): https://www.youtube.com/watch?v=cPKaq3zNmG0
- Excel Tutorials by EasyClick Academy — *How to Show or Hide the Ribbon in Excel* (`283,715` views): https://www.youtube.com/watch?v=RbGudAHsd_o
- TeachExcel — *Password Protect & Hide Worksheets in Excel* (`63,081` views): https://www.youtube.com/watch?v=bMAlW_U24tk
