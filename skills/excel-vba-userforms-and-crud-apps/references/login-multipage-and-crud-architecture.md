# Splash/Login, Role Security, `MultiPage` Shell & CRUD Architecture

Complete engineering guide for desktop-grade **Excel UserForm** applications backed by structured **`ListObject` Tables** and reusable modules **`modCompanyUI.bas`** + **`modCRUDAndSearch.bas`**.

---

## 1. Security Transparency Notice (Mandatory Disclosure)

> **HONEST SECURITY GUARD:** Excel VBA password checks, `ComputeSaltedHashHex`, and `xlSheetVeryHidden` provide **UX gating & accidental-edit protection ONLY — NOT cryptographic security**. Anyone with hex-editor tools or basic VBA cracking scripts can inspect a workbook's `vbaProject.bin`. **Never** store real banking secrets, cloud API keys, or sensitive HR credentials inside Excel worksheets or VBA modules! For true multi-user access control, migrate to SQL/Supabase/Odoo/Power Apps.

---

## 2. Splash Screen & Role-Based Login UserForm (`frmLogin`)

### Recommended Control Naming Convention (Pure ASCII)
| Control | Type | Name | Key Properties |
| :--- | :--- | :--- | :--- |
| Branding Panel | `Frame` / `Label` | `fraBrand` | `#0F172A` Navy (`RGB(15, 23, 42)`), `SpecialEffect = 0 (Flat)` |
| App Title | `Label` | `lblAppTitle` | `Segoe UI`, `16 pt` Bold, White (`RGB(255, 255, 255)`) |
| Username Input | `TextBox` | `txtUser` | `TabIndex = 0`, `BorderStyle = 1`, `SpecialEffect = 0` |
| Password Input | `TextBox` | `txtPass` | `TabIndex = 1`, **`PasswordChar = "*"`** |
| Error Toast | `Label` | `lblMsg` | Red `#DC2626` (`RGB(220, 38, 38)`), hidden until validation fails |
| Sign In Button | `Label` *(flat)* | `btnLogin` | `#185C37` Green, White bold text, `MouseMove`/`Click` micro-UX |
| Exit Button | `Label` *(flat)* | `btnExit` | `#334155` Slate, White text — closes workbook safely |

### Backing `tblUsers` Table (`SysUsers` sheet — kept `xlSheetVeryHidden`)
Columns: `Username | Role | Salt | PassHashHex | AllowedSheetsCsv | Active | DisplayName`
- Store **per-user random salt** + `ComputeSaltedHashHex(password, salt)` — **never plaintext passwords**!
- Example `AllowedSheetsCsv` values:
  - `ADMIN`: `"Home,Dashboard,DataEntry,Inventory,Accounting,ArabicRTL,Transactions"`
  - `OPERATOR`: `"Home,DataEntry,Inventory"`
  - `VIEWER`: `"Home,Dashboard"`

### Complete `frmLogin` Code-Behind
```vb
Option Explicit

Private mAttempts As Long
Private mAuthenticated As Boolean
Private mUserRole As String
Private mDisplayName As String

Private Sub UserForm_Initialize()
    Me.lblMsg.Caption = vbNullString
    Me.txtPass.PasswordChar = "*"
    Me.txtUser.SetFocus
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' CRITICAL: Never strand user with hidden Application if clicking X!
    If CloseMode = vbFormControlMenu And Not mAuthenticated Then
        SafeExitFromLogin
    End If
End Sub

Private Sub btnLogin_Click()
    Dim wsUsers As Worksheet
    Dim loUsers As ListObject
    Dim arr As Variant
    Dim r As Long
    Dim userIn As String, passIn As String
    Dim salt As String, storedHash As String, calcHash As String
    Dim allowedCsv As String

    userIn = LCase$(Trim$(Me.txtUser.Text))
    passIn = Me.txtPass.Text

    If Len(userIn) = 0 Or Len(passIn) = 0 Then
        Me.lblMsg.Caption = "Please enter username and password."
        Exit Sub
    End If

    Set wsUsers = SafeWorksheet(ThisWorkbook, "SysUsers")
    Set loUsers = SafeListObject(wsUsers, "tblUsers")
    If loUsers Is Nothing Or loUsers.DataBodyRange Is Nothing Then
        Me.lblMsg.Caption = "User directory missing."
        Exit Sub
    End If

    arr = SafeGetRangeValue2D(loUsers.DataBodyRange)
    For r = 1 To UBound(arr, 1)
        If LCase$(Trim$(CStr(arr(r, 1)))) = userIn And UCase$(Trim$(CStr(arr(r, 6)))) = "YES" Then
            salt = CStr(arr(r, 3))
            storedHash = UCase$(CStr(arr(r, 4)))
            calcHash = UCase$(ComputeSaltedHashHex(passIn, salt))

            If calcHash = storedHash Then
                mAuthenticated = True
                mUserRole = UCase$(Trim$(CStr(arr(r, 2))))
                allowedCsv = CStr(arr(r, 5))
                mDisplayName = CStr(arr(r, 7))

                ' Apply xlSheetVeryHidden role visibility (shows allowed FIRST!)
                ApplyRoleSheetVisibility allowedCsv, fallbackVisibleSheet:="Home"
                Application.Visible = True
                Unload Me

                ' Launch main Company App UserForm shell (optional)
                ' frmCompanyApp.LoadSession userIn, mUserRole, mDisplayName
                NavigateToSheet "Home"
                Exit Sub
            End If
        End If
    Next r

    mAttempts = mAttempts + 1
    Me.txtPass.Text = vbNullString
    Me.lblMsg.Caption = "Invalid credentials (" & CStr(mAttempts) & "/3)."

    If mAttempts >= 3 Then
        MsgBox "Too many failed attempts. Closing workbook.", vbExclamation, "Login"
        SafeExitFromLogin
    End If
End Sub

Private Sub btnExit_Click()
    SafeExitFromLogin
End Sub

Private Sub SafeExitFromLogin()
    On Error Resume Next
    ExitCompanyKioskMode
    Application.Visible = True
    ResetExcelStateEmergency
    Unload Me
    On Error GoTo 0
End Sub
```

### Safe Splash-Only Hide Pattern (`Application.Visible = False`)
- **ONLY** hide `Application.Visible = False` if `ThisWorkbook.BeforeClose` AND `QueryClose` **always** restore `Application.Visible = True`.
- Always leave **1 admin escape shortcut** (e.g., open file holding `Shift` bypasses `Workbook_Open`, OR provide a hidden `Exit to Excel` button visible only when `mUserRole = "ADMIN"`).

---

## 3. `MultiPage` Company App Shell (`frmCompanyApp`)

Instead of spawning 8 flickering popup forms, build **one cohesive desktop app shell**:
- **Left Sidebar (or RIGHT for Arabic RTL!):** Dark Navy `#0F172A` `Frame` (`fraNav`) containing flat navigation labels (`navOverview`, `navCustomers`, `navInventory`, `navInvoices`, `navSettings`, `navExitExcel`).
- **Top Header Bar:** Displays active module title, logged-in user badge (`Admin`), quick search box, and language toggle (`EN / AR`).
- **Main Area (`MultiPage` — `mpMain`):**
  - Set `mpMain.Style = fmTabStyleNone` (hides ugly default 1995 Windows gray tabs!).
  - Switch pages cleanly with `mpMain.Value = pageIndex` (`0 = Dashboard`, `1 = Customers CRUD`, `2 = Inventory`, `3 = Receipt Preview`, `4 = Settings`).
  - Highlight active sidebar label immediately (white bold text + `#185C37` green left accent bar `lblNavAccent.Top = activeBtn.Top`).

---

## 4. Full CRUD + `Next`/`Prev` + Live `ListBox` Search

Wired directly to **`modCRUDAndSearch.bas`** and Excel Table **`tblCustomers`**:
Columns: `ID | FullName | Phone | City | Category | CreditLimit | Notes`

### Controls on Page 1 (`mpMain.Pages(1)`)
- Inputs: `txtID` (`Locked = True`, gray `#F1F5F9`), `txtName`, `txtPhone`, `cboCity`, `cboCategory`, `txtLimit`, `txtNotes`
- Search: `txtSearch` + `lstRecords` (`ColumnCount = 7`, `ColumnWidths = "58;120;85;70;75;65;110"`)
- Buttons: `btnNew`, `btnSave` (`Add / Update`), `btnDelete`, `btnPrev`, `btnNext`, `btnReceipt`
- Status Label: `lblRecordCounter` (`"Record 1 of 42"`), `lblToast` (green/red feedback pill!)

### Complete CRUD + Navigation + Live Search Code-Behind
```vb
Option Explicit

Private mTable As ListObject
Private mCurrentListIdx As Long  ' 0-based index inside lstRecords
Private mIsNewMode As Boolean

Private Sub UserForm_Initialize()
    Set mTable = SafeListObject(SafeWorksheet(ThisWorkbook, "Customers"), "tblCustomers")
    Me.lstRecords.ColumnCount = 7
    Me.lstRecords.ColumnWidths = "58;120;85;70;75;65;100"
    RefreshListBox vbNullString
    If Me.lstRecords.ListCount > 0 Then
        Me.lstRecords.ListIndex = 0
        LoadSelectedToForm
    Else
        PrepareNewRecord
    End If
End Sub

Private Sub RefreshListBox(ByVal queryText As String)
    Dim hits As Variant
    hits = SearchTableRecords(mTable, queryText, searchColIndex:=0, caseSensitive:=False)

    Me.lstRecords.Clear
    If IsArray(hits) Then
        ' Safe even for 1 match: SearchTableRecords ALWAYS returns 2D (1..hits, 1..cols)!
        Me.lstRecords.List = hits
    End If
    UpdateCounter
End Sub

' LIVE SEARCH AS YOU TYPE (bulk Variant array scan -- instant on 10,000+ rows!)
Private Sub txtSearch_Change()
    RefreshListBox Me.txtSearch.Text
End Sub

Private Sub lstRecords_Click()
    If Me.lstRecords.ListIndex >= 0 Then
        mCurrentListIdx = Me.lstRecords.ListIndex
        LoadSelectedToForm
    End If
End Sub

Private Sub LoadSelectedToForm()
    Dim idx As Long
    idx = Me.lstRecords.ListIndex
    If idx < 0 Then Exit Sub

    mIsNewMode = False
    Me.txtID.Text = CStr(Me.lstRecords.List(idx, 0))
    Me.txtName.Text = CStr(Me.lstRecords.List(idx, 1))
    Me.txtPhone.Text = CStr(Me.lstRecords.List(idx, 2))
    Me.cboCity.Text = CStr(Me.lstRecords.List(idx, 3))
    Me.cboCategory.Text = CStr(Me.lstRecords.List(idx, 4))
    Me.txtLimit.Text = CStr(Me.lstRecords.List(idx, 5))
    Me.txtNotes.Text = CStr(Me.lstRecords.List(idx, 6))
    UpdateCounter
End Sub

Private Sub PrepareNewRecord()
    mIsNewMode = True
    Me.txtID.Text = GetNextTableID(mTable, 1, "CUST-", 4)
    Me.txtName.Text = vbNullString
    Me.txtPhone.Text = vbNullString
    Me.cboCity.Text = vbNullString
    Me.cboCategory.Text = vbNullString
    Me.txtLimit.Text = "0"
    Me.txtNotes.Text = vbNullString
    Me.txtName.SetFocus
    ShowToast "Ready for new record", isError:=False
End Sub

Private Sub btnNew_Click()
    PrepareNewRecord
End Sub

Private Sub btnSave_Click()
    Dim payload As Variant
    Dim savedID As String

    If Len(Trim$(Me.txtName.Text)) = 0 Then
        ShowToast "Customer name is required.", isError:=True
        Me.txtName.SetFocus
        Exit Sub
    End If
    If Not IsNumeric(Me.txtLimit.Text) Then
        ShowToast "Credit limit must be numeric.", isError:=True
        Me.txtLimit.SetFocus
        Exit Sub
    End If

    payload = Array(Me.txtID.Text, _
                    Trim$(Me.txtName.Text), _
                    Trim$(Me.txtPhone.Text), _
                    Trim$(Me.cboCity.Text), _
                    Trim$(Me.cboCategory.Text), _
                    CDbl(Me.txtLimit.Text), _
                    Trim$(Me.txtNotes.Text))

    If mIsNewMode Then
        savedID = InsertTableRecord(mTable, payload, 1, "CUST-")
        If Len(savedID) > 0 Then
            mIsNewMode = False
            Me.txtID.Text = savedID
            RefreshListBox Me.txtSearch.Text
            ShowToast "Saved " & savedID, isError:=False
        End If
    Else
        If UpdateTableRecord(mTable, Me.txtID.Text, payload, 1) Then
            RefreshListBox Me.txtSearch.Text
            ShowToast "Updated " & Me.txtID.Text, isError:=False
        End If
    End If
End Sub

Private Sub btnDelete_Click()
    Dim idVal As String
    idVal = Trim$(Me.txtID.Text)
    If mIsNewMode Or Len(idVal) = 0 Then Exit Sub

    If MsgBox("Delete record " & idVal & "?", vbYesNo + vbQuestion, "Confirm Delete") <> vbYes Then
        Exit Sub
    End If

    If DeleteTableRecord(mTable, idVal, 1) Then
        RefreshListBox Me.txtSearch.Text
        If Me.lstRecords.ListCount > 0 Then
            Me.lstRecords.ListIndex = 0
            LoadSelectedToForm
        Else
            PrepareNewRecord
        End If
        ShowToast "Deleted " & idVal, isError:=False
    End If
End Sub

Private Sub btnPrev_Click()
    If Me.lstRecords.ListCount = 0 Then Exit Sub
    If Me.lstRecords.ListIndex > 0 Then
        Me.lstRecords.ListIndex = Me.lstRecords.ListIndex - 1
    Else
        Me.lstRecords.ListIndex = 0
    End If
    LoadSelectedToForm
End Sub

Private Sub btnNext_Click()
    If Me.lstRecords.ListCount = 0 Then Exit Sub
    If Me.lstRecords.ListIndex < Me.lstRecords.ListCount - 1 Then
        Me.lstRecords.ListIndex = Me.lstRecords.ListIndex + 1
    End If
    LoadSelectedToForm
End Sub

Private Sub UpdateCounter()
    If Me.lstRecords.ListCount = 0 Then
        Me.lblRecordCounter.Caption = "0 records"
    Else
        Me.lblRecordCounter.Caption = "Record " & CStr(Me.lstRecords.ListIndex + 1) & _
                                      " of " & CStr(Me.lstRecords.ListCount)
    End If
End Sub
```

### Single-Row `ListBox.List` Trap
Remember: assigning a **1D array** directly to `ListBox.List` displays vertically (one column!). Our **`modCRUDAndSearch.SearchTableRecords`** **always** returns a **`(1 To hitCount, 1 To totalCols)` 2D array** — even when `hitCount = 1`!

---

## 5. Real Catalog Video References
- **First UserForm Step-by-Step:** *How To Create Your First Excel Userform In Excel | Step By Step Training* — Excel For Freelancers (`51.9 min`): https://www.youtube.com/watch?v=rTmq-EIkyi0
- **Dynamic UserForm (Single Macro):** *How To Create A Fully Dynamic Userform In Excel With A Single Macro* — Excel For Freelancers (`68.0 min`): https://www.youtube.com/watch?v=Oa480YUaJpw
- **Full POS UserForm App:** *How To Create A Point Of Sale (POS) Application In An Excel Userform* — Excel For Freelancers (`114.9 min`): https://www.youtube.com/watch?v=9biCBLwEngM
- **Hide Excel + VBA Login Form:** *How To Hide Excel And Show A UserForm Only: VBA Login Form* — Excel For Freelancers (`18.7 min`): https://www.youtube.com/watch?v=cPKaq3zNmG0
- **Arabic Username/Password Form:** *صنع واجهة دخول اسم مستخدم وكلمة مرور على الإكسل Excel Username and Password Form* — ALMUNTHIR SAFFAN (`19.9 min`, `134,547 views`): https://www.youtube.com/watch?v=GoEFqD3NLfc
- **Live Search As You Type:** *Excel UserForm Search: Filter Data Live As You Type (No Scrolling)* — Excel For Freelancers (`28.1 min`): https://www.youtube.com/watch?v=D9BzZPjN-zg
- **Multi-User Login & Sheet Lock:** *Excel Multi-User Login & Security Add-In: Lock Sheets By User* — Excel For Freelancers (`74.5 min`): https://www.youtube.com/watch?v=-22SN14gbf0
