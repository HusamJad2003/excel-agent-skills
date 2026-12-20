# Flat-UI Design, Hover/Click Micro-Interactions, Images & PDF Receipts

Turn default gray 1995 Excel UserForms into crisp, modern desktop apps with **flat buttons**, **hover/click micro-interactions**, **label tooltips**, **toast banners**, **smooth progress bars**, **localized `MsgBox` dialogs**, **dynamic image previews**, and **one-click printable PDF receipts**.

---

## 1. Modern Flat-Design Styling Tokens (Executive Palette)

Standard `CommandButton` controls always render beveled gray borders in Windows Classic styling. **Pro Pattern:** Replace primary buttons with flat **`Label` controls** (wrapped inside a crisp `Frame` or with `SpecialEffect = fmSpecialEffectFlat`, `BorderStyle = fmBorderStyleSingle`, centered vertical padding via top/bottom spacer or `TextAlign = fmTextAlignCenter`).

| Token | Hex | VBA `RGB(...)` | Role |
| :--- | :--- | :--- | :--- |
| **Sidebar Dark** | `#0F172A` | `RGB(15, 23, 42)` | Navigation rail, modal header |
| **Canvas Light** | `#F8FAFC` | `RGB(248, 250, 252)` | Form background |
| **Card White** | `#FFFFFF` | `RGB(255, 255, 255)` | Input cards, `ListBox`, preview frame |
| **Primary Green** | `#185C37` | `RGB(24, 92, 55)` | Save / Submit / Active button |
| **Primary Hover** | `#14532D` | `RGB(20, 83, 45)` | Hover shift (`-12%` brightness) |
| **Primary Press** | `#052E16` | `RGB(5, 46, 22)` | `MouseDown` tactile darken |
| **Danger Red** | `#DC2626` | `RGB(220, 38, 38)` | Delete / validation error |
| **Danger Hover** | `#B91C1C` | `RGB(185, 28, 28)` | Delete hover |
| **Border Subtle** | `#CBD5E1` | `RGB(203, 213, 225)` | Input borders, hairline dividers |
| **Text Muted** | `#475569` | `RGB(71, 85, 105)` | Field captions, tooltips |

**Typography:** `Segoe UI` (`9–10 pt` body, `10 pt` Bold buttons, `14–16 pt` Bold titles). On Arabic UI, `Segoe UI` or `Tahoma` shapes Arabic cleanly in standard Windows `MSForms` controls (`RightToLeft = True` where supported, `TextAlign = fmTextAlignRight`).

---

## 2. Hover, Click-Press & Tooltip Micro-Interactions

Since `MSForms` has no `MouseLeave` event, reset sibling hover states inside **`UserForm_MouseMove`** and **`fraHost_MouseMove`**! Track `mHoveredBtn As String` so Excel only repaints when the hovered control **actually changes** (zero flicker!).

```vb
Option Explicit

Private mHoveredBtn As String
Private mSaveOrigTop As Single
Private mSaveOrigLeft As Single

Private Sub UserForm_Initialize()
    mSaveOrigTop = Me.btnSave.Top
    mSaveOrigLeft = Me.btnSave.Left
    Me.lblTooltip.Caption = vbNullString
    ResetAllButtonVisuals
End Sub

' --- Hover ON: Save button ---
Private Sub btnSave_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, _
                              ByVal X As Single, ByVal Y As Single)
    If mHoveredBtn <> "btnSave" Then
        ResetAllButtonVisuals
        mHoveredBtn = "btnSave"
        Me.btnSave.BackColor = RGB(20, 83, 45)         ' Darker green hover
        Me.btnSave.BorderColor = RGB(134, 239, 172)    ' Subtle mint focus ring
        Me.lblTooltip.Caption = "Save current record to Excel Table (Ctrl+S)"
    End If
End Sub

' --- Tactile Press Offset: MouseDown (+1 pt down/right) ---
Private Sub btnSave_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, _
                              ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then
        Me.btnSave.BackColor = RGB(5, 46, 22)
        Me.btnSave.Top = mSaveOrigTop + 1.5
        Me.btnSave.Left = mSaveOrigLeft + 1#
    End If
End Sub

' --- Release: MouseUp (spring back!) ---
Private Sub btnSave_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, _
                            ByVal X As Single, ByVal Y As Single)
    Me.btnSave.Top = mSaveOrigTop
    Me.btnSave.Left = mSaveOrigLeft
    Me.btnSave.BackColor = RGB(20, 83, 45)
End Sub

' --- Hover OFF: Mouse returned to form canvas ---
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, _
                               ByVal X As Single, ByVal Y As Single)
    If Len(mHoveredBtn) > 0 Then
        ResetAllButtonVisuals
        mHoveredBtn = vbNullString
        Me.lblTooltip.Caption = vbNullString
    End If
End Sub

Private Sub ResetAllButtonVisuals()
    Me.btnSave.BackColor = RGB(24, 92, 55)
    Me.btnSave.BorderColor = RGB(24, 92, 55)
    Me.btnSave.Top = mSaveOrigTop
    Me.btnSave.Left = mSaveOrigLeft

    Me.btnDelete.BackColor = RGB(220, 38, 38)
    Me.btnDelete.BorderColor = RGB(220, 38, 38)
End Sub
```

**Note on `ControlTipText`:** Built-in `ControlTipText` pops up slowly (~1 s delay) and breaks styling; a crisp live **`lblTooltip`** bar in the bottom status strip reacts **instantaneously** on `MouseMove`!

---

## 3. Status Toast Banner & Smooth Progress Bar

### Status Toast Banner (`ShowToast`)
Place a flat `Label` (`lblToast`) at the top-right or bottom bar (`Visible = False` by default):
```vb
Public Sub ShowToast(ByVal messageText As String, Optional ByVal isError As Boolean = False)
    With Me.lblToast
        .Caption = "  " & messageText
        .ForeColor = RGB(255, 255, 255)
        .BackColor = IIf(isError, RGB(220, 38, 38), RGB(24, 92, 55))
        .BorderColor = IIf(isError, RGB(153, 27, 27), RGB(20, 83, 45))
        .Visible = True
    End With
    Me.Repaint
End Sub
```
*(Optional auto-clear after ~3 seconds via `Application.OnTime Now + TimeValue("00:00:03"), "HideToastCallback"` — always cancel pending `OnTime` in `Workbook_BeforeClose` with `Schedule:=False`!)*

### Smooth Flat Progress Bar (Track `fraBarBg` + Fill `lblBarFill` + `lblPct`)
Avoid the clunky Windows `ProgressBar` ActiveX OCX (which breaks on 64-bit Office!). Build a **100% native `MSForms` progress bar**:
- Outer track: `lblBarTrack` (`Height = 14`, `Width = 240`, `BackColor = RGB(226, 232, 240)`)
- Inner bar: `lblBarFill` (`Height = 14`, `Width = 0`, `BackColor = RGB(24, 92, 55)`)
- Percent text: `lblPct` (`"0%"`)

```vb
Public Sub UpdateProgressBar(ByVal currentStep As Long, _
                             ByVal totalSteps As Long, _
                             Optional ByVal stepLabel As String = vbNullString)
    Dim ratio As Double
    Static lastDrawnPct As Long
    Dim pct As Long

    If totalSteps <= 0 Then Exit Sub
    ratio = CDbl(currentStep) / CDbl(totalSteps)
    If ratio < 0# Then ratio = 0#
    If ratio > 1# Then ratio = 1#

    pct = CLng(ratio * 100#)
    ' Throttle repaint to every 2% change (keeps batch loops blazing fast!)
    If pct = lastDrawnPct And currentStep < totalSteps Then Exit Sub
    lastDrawnPct = pct

    Me.lblBarFill.Width = Me.lblBarTrack.Width * ratio
    Me.lblPct.Caption = CStr(pct) & "%" & IIf(Len(stepLabel) > 0, " - " & stepLabel, vbNullString)
    DoEvents
End Sub
```

**Performance Tip:** Never call `DoEvents` on *every* single row of a 50,000-row loop — throttling to every `2%` (50 refreshes total) looks silky smooth while adding `< 0.05 s` overhead!

---

## 4. Input Validation & Localized `MsgBox` Pattern

Store UI messages in a hidden **`i18n`** sheet (`Key | EN | AR | FR`) so Arabic, French, and English users see crisp native prompts without editing VBA code or risking VBE codepage `?` corruption:

```vb
' Looks up localized string from hidden sheet "i18n" (fallback to key if absent)
Public Function GetUIText(ByVal msgKey As String, ByVal langCode As String) As String
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim arr As Variant
    Dim r As Long
    Dim colIdx As Long

    Set ws = SafeWorksheet(ThisWorkbook, "i18n")
    Set lo = SafeListObject(ws, "tblI18n")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then
        GetUIText = msgKey
        Exit Function
    End If

    Select Case UCase$(Trim$(langCode))
        Case "AR": colIdx = 3
        Case "FR": colIdx = 4
        Case Else: colIdx = 2 ' EN default
    End Select

    arr = SafeGetRangeValue2D(lo.DataBodyRange)
    For r = 1 To UBound(arr, 1)
        If StrComp(Trim$(CStr(arr(r, 1))), msgKey, vbTextCompare) = 0 Then
            GetUIText = CStr(arr(r, colIdx))
            Exit Function
        End If
    Next r
    GetUIText = msgKey
End Function
```

For Arabic `MsgBox` alignment on Windows, add **`vbMsgBoxRtlReading + vbMsgBoxRight`**:
```vb
Dim flags As Long
flags = vbYesNo + vbQuestion
If UCase$(langCode) = "AR" Then flags = flags + vbMsgBoxRtlReading + vbMsgBoxRight
If MsgBox(GetUIText("CONFIRM_DELETE", langCode), flags, GetUIText("TITLE_CONFIRM", langCode)) <> vbYes Then Exit Sub
```

### Live Field Validation Helper (`HighlightInvalidField`)
- Invalid input: `ctrl.BorderColor = RGB(220, 38, 38)` + `ctrl.BackColor = RGB(254, 242, 242)` (soft rose tint!).
- Valid reset: `ctrl.BorderColor = RGB(203, 213, 225)` + `ctrl.BackColor = RGB(255, 255, 255)`.

---

## 5. Dynamic Image Preview (`LoadPicture` Safe Pattern)

Used for employee badges, product photos, QR codes, or asset pictures on `imgPreview`:
- Set `imgPreview.PictureSizeMode = fmPictureSizeModeZoom` (**NEVER** `Stretch`, which distorts product photos!).
- Set `imgPreview.PictureAlignment = fmPictureAlignmentCenter`.
- **Guard missing files** + **supported formats** (`LoadPicture` natively reads `.bmp`, `.jpg`, `.gif`, `.wmf`; **modern `.png` with alpha is NOT natively supported by VBA `LoadPicture`** — convert thumbnails to `.jpg`/`.bmp`!).

```vb
Public Sub PreviewProductImage(ByVal imgCtrl As MSForms.Image, _
                               ByVal folderPath As String, _
                               ByVal skuCode As String, _
                               Optional ByVal fallbackPath As String = vbNullString)
    Dim fso As Object
    Dim candidate As String
    Dim sep As String

    On Error GoTo ClearImg
    Set fso = CreateObject("Scripting.FileSystemObject")
    sep = Application.PathSeparator
    If Right$(folderPath, 1) <> sep Then folderPath = folderPath & sep

    candidate = folderPath & SanitizeFileName(skuCode, "NO_IMAGE") & ".jpg"
    imgCtrl.PictureSizeMode = fmPictureSizeModeZoom

    If fso.FileExists(candidate) Then
        imgCtrl.Picture = LoadPicture(candidate)
    ElseIf Len(fallbackPath) > 0 And fso.FileExists(fallbackPath) Then
        imgCtrl.Picture = LoadPicture(fallbackPath)
    Else
        imgCtrl.Picture = LoadPicture(vbNullString) ' Clears previous photo safely
    End If
    Exit Sub

ClearImg:
    On Error Resume Next
    imgCtrl.Picture = LoadPicture(vbNullString)
    On Error GoTo 0
End Sub
```

---

## 6. One-Click Printable Receipt PDF Trigger

Connect the UserForm's **`Print Receipt`** button directly to **`modExportPDF.ExportReceiptRangeToPDF`**:
```vb
Private Sub btnReceipt_Click()
    Dim wsRec As Worksheet
    Dim outFolder As String
    Dim pdfPath As String

    Set wsRec = SafeWorksheet(ThisWorkbook, "ReceiptTemplate")
    If wsRec Is Nothing Then Exit Sub

    ' Populate template cells from current record BEFORE exporting
    wsRec.Range("C5").Value2 = Me.txtID.Text
    wsRec.Range("C6").Value2 = Me.txtName.Text
    wsRec.Range("F5").Value2 = Format$(Date, "yyyy-mm-dd")
    wsRec.Calculate

    outFolder = ThisWorkbook.Path & Application.PathSeparator & "Receipts"
    pdfPath = ExportReceiptRangeToPDF(wsRec, _
                                      wsRec.Range("A1:G32"), _
                                      outFolder, _
                                      Me.txtID.Text, _
                                      pdfPaperA4, _
                                      openAfterPublish:=True)

    If Len(pdfPath) > 0 Then
        ShowToast "Receipt exported: " & Mid$(pdfPath, InStrRev(pdfPath, "\") + 1), False
    Else
        ShowToast "Receipt export failed (check SysErrorLog).", True
    End If
End Sub
```
*(Guard `Len(ThisWorkbook.Path) = 0` for unsaved workbooks or OneDrive HTTPS URLs — prompt user via `Application.FileDialog(msoFileDialogFolderPicker)` when `ThisWorkbook.Path` starts with `"http"`!)*

---

## 7. Real Catalog Video References
- **Auto-Size & Position Images VBA:** *Insert Picture In Excel VBA: Auto Size & Position Images [Free Download]* — Excel For Freelancers (`28.5 min`): https://www.youtube.com/watch?v=FtQg4zBPvcw
- **Color Picker VBA for UserForms:** *Color Picker In Excel VBA: Recolor Dashboards, Charts & UserForms [Free Download]* — Excel For Freelancers (`25.4 min`): https://www.youtube.com/watch?v=rN_3eWxk_bs
- **Data Validation Blocking Bad Data:** *Excel Data Entry Form With Validation: Block Bad Data With VBA* — Excel For Freelancers (`40.9 min`): https://www.youtube.com/watch?v=h1Nhgyp7hLk
- **Multi-Page Invoice + Repeating Headers PDF:** *Multi-Page Invoice In Excel: Unlimited Items, Repeating Headers + PDF* — Excel For Freelancers (`107.5 min`): https://www.youtube.com/watch?v=eF678YvQ93g
- **One-Click Invoice PDF Export:** *Automate Invoices in Excel (1-Click Export as PDF)* — Kenji Explains (`15.2 min`): https://www.youtube.com/watch?v=vbu4YOpE7QQ
