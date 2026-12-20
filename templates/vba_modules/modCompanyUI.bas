Attribute VB_Name = "modCompanyUI"
Option Explicit

' =============================================================================
' Module:  modCompanyUI
' Purpose: Company Interface App Shell utilities -- Kiosk mode toggle/restore,
'          single shared parameterized sheet navigator, active sidebar button
'          highlighter, xlSheetVeryHidden role gating, Arabic RTL helper,
'          ChrW Unicode builder, and overflow-safe salted UX-gating hash.
' Depends: modErrorAndSpeed.bas
' Notes:   Pure ASCII source (CP1252/CP1256/UTF-8 import-safe).
'          IMPORTANT: Role visibility & VBA hashes provide UX gating ONLY,
'          NOT cryptographic security against determined attackers.
' =============================================================================

Public Const DEFAULT_SIDEBAR_PREFIX As String = "nav_"

' Default Executive palette (matches Company Interface Showcase)
Private Const CLR_ACTIVE_FILL_R As Long = 24     ' #185C37 Excel Green
Private Const CLR_ACTIVE_FILL_G As Long = 92
Private Const CLR_ACTIVE_FILL_B As Long = 55

Private Const CLR_INACTIVE_FILL_R As Long = 15   ' #0F172A Navy Sidebar
Private Const CLR_INACTIVE_FILL_G As Long = 23
Private Const CLR_INACTIVE_FILL_B As Long = 42

Private Const CLR_ACTIVE_TEXT_R As Long = 255    ' #FFFFFF
Private Const CLR_ACTIVE_TEXT_G As Long = 255
Private Const CLR_ACTIVE_TEXT_B As Long = 255

Private Const CLR_INACTIVE_TEXT_R As Long = 203  ' #CBD5E1 Slate Muted
Private Const CLR_INACTIVE_TEXT_G As Long = 213
Private Const CLR_INACTIVE_TEXT_B As Long = 225

Private mKioskActive As Boolean

' -----------------------------------------------------------------------------
' Enters desktop-app Kiosk Mode safely (hides Ribbon, Formula Bar, Tabs, etc.).
' ALWAYS call ExitCompanyKioskMode inside Workbook_BeforeClose.
' -----------------------------------------------------------------------------
Public Sub EnterCompanyKioskMode(Optional ByVal targetSheetName As String = "Home", _
                                 Optional ByVal hideRibbon As Boolean = True, _
                                 Optional ByVal hideFormulaBar As Boolean = True, _
                                 Optional ByVal hideHeadings As Boolean = True, _
                                 Optional ByVal hideTabs As Boolean = True, _
                                 Optional ByVal hideStatusBar As Boolean = False)
    Const PROC_NAME As String = "modCompanyUI.EnterCompanyKioskMode"
    Dim ws As Worksheet

    On Error GoTo ErrHandler
    EnterFastMode "Loading workspace...", disableCalculation:=False, showWaitCursor:=False

    If Len(Trim$(targetSheetName)) > 0 Then
        Set ws = SafeWorksheet(ThisWorkbook, targetSheetName)
        If Not ws Is Nothing Then
            If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
            ws.Activate
        End If
    End If

    If hideRibbon Then
        SetRibbonVisible False
    End If

    Application.DisplayFormulaBar = Not hideFormulaBar
    If hideStatusBar Then
        Application.DisplayStatusBar = False
    End If

    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayWorkbookTabs = Not hideTabs
        ActiveWindow.DisplayHeadings = Not hideHeadings
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.WindowState = xlMaximized
    End If

    mKioskActive = True

CleanExit:
    ExitFastMode
    Exit Sub

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, targetSheetName, showDialog:=True
    Resume CleanExit
End Sub

' -----------------------------------------------------------------------------
' Restores standard Excel Ribbon, Formula Bar, Headings, Tabs & Status Bar.
' Safe to call even if VBA state was reset (always forces chrome back ON).
' -----------------------------------------------------------------------------
Public Sub ExitCompanyKioskMode(Optional ByVal restoreGridlinesOnActive As Boolean = False)
    On Error Resume Next
    SetRibbonVisible True
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    Application.Visible = True

    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayWorkbookTabs = True
        ActiveWindow.DisplayHeadings = True
        If restoreGridlinesOnActive Then
            ActiveWindow.DisplayGridlines = True
        End If
    End If

    mKioskActive = False
    On Error GoTo 0
End Sub

Public Function IsKioskModeActive() As Boolean
    IsKioskModeActive = mKioskActive
End Function

' -----------------------------------------------------------------------------
' Single shared parameterized navigation macro for ALL sidebar buttons/shapes.
' Assign this macro to every shape named e.g. "nav_Dashboard", "nav_Inventory",
' or pass explicit targetSheetName from code.
' -----------------------------------------------------------------------------
Public Sub NavigateToSheet(Optional ByVal targetSheetName As String = vbNullString, _
                           Optional ByVal sidebarPrefix As String = DEFAULT_SIDEBAR_PREFIX)
    Const PROC_NAME As String = "modCompanyUI.NavigateToSheet"
    Dim resolvedName As String
    Dim callerName As String
    Dim wsTarget As Worksheet
    Dim shp As Shape

    On Error GoTo ErrHandler
    resolvedName = Trim$(targetSheetName)

    If Len(resolvedName) = 0 Then
        On Error Resume Next
        callerName = CStr(Application.Caller)
        On Error GoTo ErrHandler

        If Len(callerName) > 0 Then
            If TypeOf ActiveSheet Is Worksheet Then
                Set shp = SafeShapeByName(ActiveSheet, callerName)
            End If
            If Not shp Is Nothing Then
                If Len(Trim$(shp.AlternativeText)) > 0 Then
                    resolvedName = Trim$(shp.AlternativeText)
                End If
            End If

            If Len(resolvedName) = 0 Then
                If StrComp(Left$(callerName, Len(sidebarPrefix)), sidebarPrefix, vbTextCompare) = 0 Then
                    resolvedName = Mid$(callerName, Len(sidebarPrefix) + 1)
                Else
                    resolvedName = callerName
                End If
            End If
        End If
    End If

    If Len(resolvedName) = 0 Then Exit Sub

    Set wsTarget = SafeWorksheet(ThisWorkbook, resolvedName)
    If wsTarget Is Nothing Then
        MsgBox "Target sheet not found: " & resolvedName, vbExclamation + vbOKOnly, "Navigation"
        Exit Sub
    End If

    If wsTarget.Visible <> xlSheetVisible Then
        MsgBox "Access to '" & resolvedName & "' is restricted for your current role.", _
               vbInformation + vbOKOnly, "Navigation"
        Exit Sub
    End If

    EnterFastMode disableCalculation:=False, showWaitCursor:=False
    wsTarget.Activate
    wsTarget.Range("A1").Select
    HighlightActiveSidebarButton wsTarget, wsTarget.Name, sidebarPrefix

CleanExit:
    ExitFastMode
    Exit Sub

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, resolvedName, showDialog:=True
    Resume CleanExit
End Sub

' -----------------------------------------------------------------------------
' Highlights the active sidebar button matching sidebarPrefix & activeSheetName
' and resets sibling nav buttons to inactive sidebar styling.
' Pass -1 for RGB params to use the default executive Navy/Excel-Green palette.
' -----------------------------------------------------------------------------
Public Sub HighlightActiveSidebarButton(ByVal ws As Worksheet, _
                                        ByVal activeSheetName As String, _
                                        Optional ByVal sidebarPrefix As String = DEFAULT_SIDEBAR_PREFIX, _
                                        Optional ByVal activeFillRGB As Long = -1, _
                                        Optional ByVal inactiveFillRGB As Long = -1, _
                                        Optional ByVal activeTextRGB As Long = -1, _
                                        Optional ByVal inactiveTextRGB As Long = -1)
    Dim shp As Shape
    Dim targetKey As String
    Dim isMatch As Boolean
    Dim fillOn As Long, fillOff As Long, txtOn As Long, txtOff As Long

    If ws Is Nothing Then Exit Sub
    On Error GoTo ErrHandler

    fillOn = IIf(activeFillRGB >= 0, activeFillRGB, RGB(CLR_ACTIVE_FILL_R, CLR_ACTIVE_FILL_G, CLR_ACTIVE_FILL_B))
    fillOff = IIf(inactiveFillRGB >= 0, inactiveFillRGB, RGB(CLR_INACTIVE_FILL_R, CLR_INACTIVE_FILL_G, CLR_INACTIVE_FILL_B))
    txtOn = IIf(activeTextRGB >= 0, activeTextRGB, RGB(CLR_ACTIVE_TEXT_R, CLR_ACTIVE_TEXT_G, CLR_ACTIVE_TEXT_B))
    txtOff = IIf(inactiveTextRGB >= 0, inactiveTextRGB, RGB(CLR_INACTIVE_TEXT_R, CLR_INACTIVE_TEXT_G, CLR_INACTIVE_TEXT_B))

    targetKey = sidebarPrefix & activeSheetName

    For Each shp In ws.Shapes
        If StrComp(Left$(shp.Name, Len(sidebarPrefix)), sidebarPrefix, vbTextCompare) = 0 Then
            isMatch = (StrComp(shp.Name, targetKey, vbTextCompare) = 0) Or _
                      (StrComp(Trim$(shp.AlternativeText), activeSheetName, vbTextCompare) = 0)

            shp.Fill.Visible = msoTrue
            shp.Fill.Solid
            shp.Fill.ForeColor.RGB = IIf(isMatch, fillOn, fillOff)

            ApplyShapeButtonTextStyle shp, IIf(isMatch, txtOn, txtOff), isMatch
        End If
    Next shp
    Exit Sub

ErrHandler:
    LogError "modCompanyUI.HighlightActiveSidebarButton", Err.Number, Err.Description, ws.Name
End Sub

' -----------------------------------------------------------------------------
' Role-based visibility toggle using xlSheetVeryHidden.
' Always reveals permitted sheets FIRST so Excel never hits "zero visible".
' allowedSheetsCsv example: "Home,Dashboard,Inventory"
' -----------------------------------------------------------------------------
Public Sub ApplyRoleSheetVisibility(ByVal allowedSheetsCsv As String, _
                                    Optional ByVal fallbackVisibleSheet As String = "Home", _
                                    Optional ByVal targetWorkbook As Workbook = Nothing)
    Const PROC_NAME As String = "modCompanyUI.ApplyRoleSheetVisibility"
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim allowDict As Object
    Dim parts() As String
    Dim i As Long
    Dim token As String
    Dim visibleCount As Long
    Dim wsFallback As Worksheet

    On Error GoTo ErrHandler
    If targetWorkbook Is Nothing Then
        Set wb = ThisWorkbook
    Else
        Set wb = targetWorkbook
    End If

    Set allowDict = CreateObject("Scripting.Dictionary")
    allowDict.CompareMode = 1 ' vbTextCompare

    If Len(Trim$(allowedSheetsCsv)) > 0 Then
        parts = Split(allowedSheetsCsv, ",")
        For i = LBound(parts) To UBound(parts)
            token = Trim$(parts(i))
            If Len(token) > 0 Then
                If Not allowDict.Exists(token) Then allowDict.Add token, True
            End If
        Next i
    End If

    ' Pass 1: Show all allowed sheets FIRST so >= 1 sheet is visible.
    For Each ws In wb.Worksheets
        If allowDict.Exists(ws.Name) Then
            ws.Visible = xlSheetVisible
            visibleCount = visibleCount + 1
        End If
    Next ws

    ' Safety guard: ensure at least one visible sheet before hiding anything.
    If visibleCount = 0 Then
        Set wsFallback = SafeWorksheet(wb, fallbackVisibleSheet)
        If wsFallback Is Nothing Then Set wsFallback = wb.Worksheets(1)
        wsFallback.Visible = xlSheetVisible
        If Not allowDict.Exists(wsFallback.Name) Then allowDict.Add wsFallback.Name, True
    End If

    ' Pass 2: Set all non-allowed sheets to xlSheetVeryHidden.
    For Each ws In wb.Worksheets
        If Not allowDict.Exists(ws.Name) Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    Exit Sub

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, allowedSheetsCsv, showDialog:=True
End Sub

' -----------------------------------------------------------------------------
' Sets worksheet reading direction for Arabic/Hebrew RTL or English/French LTR.
' -----------------------------------------------------------------------------
Public Sub ApplySheetDirectionRTL(ByVal ws As Worksheet, ByVal useRTL As Boolean)
    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Sub
    ws.DisplayRightToLeft = useRTL
    Exit Sub
ErrHandler:
    LogError "modCompanyUI.ApplySheetDirectionRTL", Err.Number, Err.Description, ws.Name
End Sub

' -----------------------------------------------------------------------------
' Mirrors sidebar panel & button shapes between left edge (LTR) and right edge
' (RTL) within a sheet canvas spanning columns 1..canvasRightCol.
' -----------------------------------------------------------------------------
Public Sub MirrorSidebarShapesForRTL(ByVal ws As Worksheet, _
                                     ByVal sidebarPrefix As String, _
                                     ByVal panelShapeName As String, _
                                     ByVal canvasRightCol As Long, _
                                     ByVal useRTL As Boolean)
    Dim canvasWidth As Double
    Dim shp As Shape
    Dim panelShp As Shape
    Dim targetPanelLeft As Double
    Dim deltaLeft As Double

    On Error GoTo ErrHandler
    If ws Is Nothing Or canvasRightCol < 1 Then Exit Sub

    canvasWidth = ws.Range(ws.Cells(1, 1), ws.Cells(1, canvasRightCol)).Width
    Set panelShp = SafeShapeByName(ws, panelShapeName)
    If panelShp Is Nothing Then Exit Sub

    If useRTL Then
        targetPanelLeft = canvasWidth - panelShp.Width
    Else
        targetPanelLeft = 0#
    End If
    deltaLeft = targetPanelLeft - panelShp.Left
    panelShp.Left = targetPanelLeft

    For Each shp In ws.Shapes
        If StrComp(Left$(shp.Name, Len(sidebarPrefix)), sidebarPrefix, vbTextCompare) = 0 Then
            shp.Left = shp.Left + deltaLeft
        End If
    Next shp
    Exit Sub

ErrHandler:
    LogError "modCompanyUI.MirrorSidebarShapesForRTL", Err.Number, Err.Description, ws.Name
End Sub

' -----------------------------------------------------------------------------
' Pure-ASCII Unicode string builder using ChrW code points.
' Example: ArChrW(&H645, &H631, &H62D, &H628, &H627) -> Arabic greeting.
' -----------------------------------------------------------------------------
Public Function BuildUnicodeText(ParamArray codePoints() As Variant) As String
    Dim i As Long
    Dim buf As String
    For i = LBound(codePoints) To UBound(codePoints)
        buf = buf & ChrW(CLng(codePoints(i)))
    Next i
    BuildUnicodeText = buf
End Function

' -----------------------------------------------------------------------------
' Detects if text contains Arabic Unicode block characters (U+0600..U+06FF).
' -----------------------------------------------------------------------------
Public Function ContainsArabicScript(ByVal textVal As String) As Boolean
    Dim i As Long
    Dim chCode As Long
    For i = 1 To Len(textVal)
        chCode = AscW(Mid$(textVal, i, 1))
        If chCode < 0 Then chCode = chCode + 65536
        If (chCode >= &H600 And chCode <= &H6FF) Or _
           (chCode >= &H750 And chCode <= &H77F) Or _
           (chCode >= &H8A0 And chCode <= &H8FF) Then
            ContainsArabicScript = True
            Exit Function
        End If
    Next i
End Function

' -----------------------------------------------------------------------------
' Overflow-safe deterministic 32-hex-char salted hash (4 prime lanes on Double,
' exact integer arithmetic < 2^53). Works on Windows & Mac Excel with zero refs.
' UX-GATING ONLY -- DO NOT use for real cryptographic secret storage!
' -----------------------------------------------------------------------------
Public Function ComputeSaltedHashHex(ByVal plainText As String, ByVal saltText As String) As String
    Const MOD_PRIME As Double = 2147483647#   ' 2^31 - 1 (Mersenne prime)
    Dim combined As String
    Dim i As Long
    Dim ch As Double
    Dim h1 As Double, h2 As Double, h3 As Double, h4 As Double

    combined = saltText & ":" & plainText & ":" & CStr(Len(plainText))
    h1 = 173258419#
    h2 = 402323341#
    h3 = 19088743#
    h4 = 890123456#

    For i = 1 To Len(combined)
        ch = CDbl(AscW(Mid$(combined, i, 1)))
        If ch < 0 Then ch = ch + 65536#
        h1 = ModDouble(h1 * 131# + ch + CDbl(i), MOD_PRIME)
        h2 = ModDouble(h2 * 65599# + ch * 17# + 7#, MOD_PRIME)
        h3 = ModDouble(h3 * 257# + h1 + ch * 31#, MOD_PRIME)
        h4 = ModDouble(h4 * 331# + h2 + ch * 53#, MOD_PRIME)
    Next i

    ComputeSaltedHashHex = Right$("00000000" & Hex$(CLng(h1)), 8) & _
                           Right$("00000000" & Hex$(CLng(h2)), 8) & _
                           Right$("00000000" & Hex$(CLng(h3)), 8) & _
                           Right$("00000000" & Hex$(CLng(h4)), 8)
End Function

' -----------------------------------------------------------------------------
' Private helpers
' -----------------------------------------------------------------------------
Private Sub SetRibbonVisible(ByVal isVisible As Boolean)
    On Error Resume Next
    If isVisible Then
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",True)"
    Else
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"
    End If
    On Error GoTo 0
End Sub

Private Function SafeShapeByName(ByVal ws As Worksheet, ByVal shapeName As String) As Shape
    Dim shp As Shape
    If ws Is Nothing Or Len(Trim$(shapeName)) = 0 Then Exit Function
    On Error Resume Next
    Set shp = ws.Shapes(shapeName)
    On Error GoTo 0
    Set SafeShapeByName = shp
End Function

Private Function ModDouble(ByVal valueNum As Double, ByVal divisorNum As Double) As Double
    ModDouble = valueNum - Fix(valueNum / divisorNum) * divisorNum
End Function

Private Sub ApplyShapeButtonTextStyle(ByVal shp As Shape, ByVal textColorRGB As Long, ByVal isBold As Boolean)
    On Error Resume Next
    If shp.TextFrame2.HasText Then
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = textColorRGB
        shp.TextFrame2.TextRange.Font.Bold = IIf(isBold, msoTrue, msoFalse)
    End If
    On Error GoTo 0
End Sub
