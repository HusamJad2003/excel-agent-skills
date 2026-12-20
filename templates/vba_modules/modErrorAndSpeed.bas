Attribute VB_Name = "modErrorAndSpeed"
Option Explicit

' =============================================================================
' Module:  modErrorAndSpeed
' Purpose: Production VBA speed-state guard (supports nested calls), structured
'          error logger (SysErrorLog sheet), safe object lookups, 2D array read
'          helper, and status bar toast utilities.
' Notes:   Pure ASCII source (CP1252/CP1256/UTF-8 import-safe).
'          Requires zero external VBA library references.
' =============================================================================

Public Const ERROR_LOG_SHEET As String = "SysErrorLog"

Private Type TSpeedState
    ScreenUpdating As Boolean
    Calculation As XlCalculation
    EnableEvents As Boolean
    DisplayAlerts As Boolean
    DisplayStatusBar As Boolean
    Cursor As XlMousePointer
    IsCaptured As Boolean
End Type

Private mSavedState As TSpeedState
Private mStateDepth As Long
Private mInErrorLog As Boolean

' -----------------------------------------------------------------------------
' Enters high-speed batch mode and captures prior Excel state once (nest-safe).
' Always pair with ExitFastMode in a CleanExit: label.
' -----------------------------------------------------------------------------
Public Sub EnterFastMode(Optional ByVal statusMessage As String = vbNullString, _
                         Optional ByVal disableCalculation As Boolean = True, _
                         Optional ByVal showWaitCursor As Boolean = True)
    On Error GoTo ErrHandler

    If mStateDepth = 0 Then
        mSavedState.ScreenUpdating = Application.ScreenUpdating
        mSavedState.EnableEvents = Application.EnableEvents
        mSavedState.DisplayAlerts = Application.DisplayAlerts
        mSavedState.DisplayStatusBar = Application.DisplayStatusBar
        mSavedState.Cursor = Application.Cursor
        mSavedState.Calculation = CaptureCalculationSafe()
        mSavedState.IsCaptured = True
    End If

    mStateDepth = mStateDepth + 1

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    If disableCalculation Then
        SetCalculationSafe xlCalculationManual
    End If

    If showWaitCursor Then
        Application.Cursor = xlWait
    End If

    If Len(statusMessage) > 0 Then
        Application.DisplayStatusBar = True
        Application.StatusBar = statusMessage
    End If
    Exit Sub

ErrHandler:
    ' Never block execution on state tweak errors; ensure counter stays safe.
    If mStateDepth = 0 Then mSavedState.IsCaptured = False
    Err.Clear
End Sub

' -----------------------------------------------------------------------------
' Decrements nesting depth and restores Excel state when outer call finishes.
' -----------------------------------------------------------------------------
Public Sub ExitFastMode(Optional ByVal forceRestore As Boolean = False)
    On Error Resume Next

    If forceRestore Then
        mStateDepth = 0
    ElseIf mStateDepth > 0 Then
        mStateDepth = mStateDepth - 1
    End If

    If mStateDepth > 0 Then Exit Sub

    If mSavedState.IsCaptured Then
        SetCalculationSafe mSavedState.Calculation
        Application.ScreenUpdating = mSavedState.ScreenUpdating
        Application.EnableEvents = mSavedState.EnableEvents
        Application.DisplayAlerts = mSavedState.DisplayAlerts
        Application.DisplayStatusBar = mSavedState.DisplayStatusBar
        Application.Cursor = mSavedState.Cursor
        mSavedState.IsCaptured = False
    Else
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        Application.Cursor = xlDefault
    End If

    Application.StatusBar = False
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Emergency state reset callable from Immediate Window or ribbon button.
' -----------------------------------------------------------------------------
Public Sub ResetExcelStateEmergency()
    On Error Resume Next
    mStateDepth = 0
    mSavedState.IsCaptured = False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.DisplayStatusBar = True
    Application.Calculation = xlCalculationAutomatic
    Application.Cursor = xlDefault
    Application.CutCopyMode = False
    Application.StatusBar = False
    Application.PrintCommunication = True
    Application.Visible = True
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Central error handler: restores UI state, writes audit log, optional dialog.
' -----------------------------------------------------------------------------
Public Sub HandleError(ByVal procName As String, _
                       ByVal errNum As Long, _
                       ByVal errDesc As String, _
                       Optional ByVal contextInfo As String = vbNullString, _
                       Optional ByVal showDialog As Boolean = True, _
                       Optional ByVal dialogTitle As String = "Application Error")
    ExitFastMode forceRestore:=True
    LogError procName, errNum, errDesc, contextInfo

    If showDialog Then
        Dim msg As String
        msg = "Procedure: " & procName & vbCrLf & _
              "Error " & CStr(errNum) & ": " & errDesc
        If Len(contextInfo) > 0 Then
            msg = msg & vbCrLf & "Context: " & contextInfo
        End If
        msg = msg & vbCrLf & vbCrLf & "Details were recorded in sheet '" & ERROR_LOG_SHEET & "'."
        MsgBox msg, vbCritical + vbOKOnly, dialogTitle
    End If
End Sub

' -----------------------------------------------------------------------------
' Appends one structured error row to ERROR_LOG_SHEET (creates sheet if absent).
' -----------------------------------------------------------------------------
Public Sub LogError(ByVal procName As String, _
                    ByVal errNum As Long, _
                    ByVal errDesc As String, _
                    Optional ByVal contextInfo As String = vbNullString, _
                    Optional ByVal targetWorkbook As Workbook = Nothing)
    If mInErrorLog Then Exit Sub
    mInErrorLog = True

    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim nextRow As Long
    Dim rowData(1 To 1, 1 To 7) As Variant
    Dim wb As Workbook

    On Error GoTo LogFail
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False

    If targetWorkbook Is Nothing Then
        Set wb = ThisWorkbook
    Else
        Set wb = targetWorkbook
    End If

    Set ws = EnsureLogSheet(ERROR_LOG_SHEET, wb)
    If ws Is Nothing Then GoTo LogFail

    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If nextRow < 2 Then nextRow = 2

    rowData(1, 1) = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    rowData(1, 2) = Environ$("USERNAME")
    rowData(1, 3) = procName
    rowData(1, 4) = errNum
    rowData(1, 5) = errDesc
    rowData(1, 6) = contextInfo
    rowData(1, 7) = wb.Name

    ws.Cells(nextRow, 1).Resize(1, 7).Value2 = rowData
    ws.Cells(nextRow, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"

LogFail:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    mInErrorLog = False
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Ensures the audit log sheet exists with styled headers (kept VeryHidden).
' -----------------------------------------------------------------------------
Public Function EnsureLogSheet(Optional ByVal sheetName As String = ERROR_LOG_SHEET, _
                               Optional ByVal targetWorkbook As Workbook = Nothing) As Worksheet
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim headers As Variant

    On Error GoTo ErrHandler
    If targetWorkbook Is Nothing Then
        Set wb = ThisWorkbook
    Else
        Set wb = targetWorkbook
    End If

    Set ws = SafeWorksheet(wb, sheetName)
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
        headers = Array("Timestamp", "User", "Procedure", "ErrNumber", "Description", "Context", "Workbook")
        ws.Range("A1").Resize(1, 7).Value = headers
        With ws.Range("A1:G1")
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(15, 23, 42)
        End With
        ws.Columns("A:G").ColumnWidth = 22
        ws.Columns("A").NumberFormat = "yyyy-mm-dd hh:mm:ss"
        ws.Columns("D").ColumnWidth = 12
        ws.Columns("E").ColumnWidth = 42
        ws.Visible = xlSheetVeryHidden
    End If

    Set EnsureLogSheet = ws
    Exit Function

ErrHandler:
    Set EnsureLogSheet = Nothing
End Function

' -----------------------------------------------------------------------------
' Safely retrieves a worksheet by tab name without throwing Runtime Error 9.
' -----------------------------------------------------------------------------
Public Function SafeWorksheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    If wb Is Nothing Or Len(Trim$(sheetName)) = 0 Then Exit Function
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    Set SafeWorksheet = ws
End Function

' -----------------------------------------------------------------------------
' Safely retrieves a ListObject (Excel Table) by name on a given worksheet.
' -----------------------------------------------------------------------------
Public Function SafeListObject(ByVal ws As Worksheet, ByVal tableName As String) As ListObject
    Dim lo As ListObject
    If ws Is Nothing Or Len(Trim$(tableName)) = 0 Then Exit Function
    On Error Resume Next
    Set lo = ws.ListObjects(tableName)
    On Error GoTo 0
    Set SafeListObject = lo
End Function

' -----------------------------------------------------------------------------
' Always returns a 1-based 2D Variant array even for a single-cell Range.
' -----------------------------------------------------------------------------
Public Function SafeGetRangeValue2D(ByVal rng As Range) As Variant
    Dim singleCell(1 To 1, 1 To 1) As Variant
    If rng Is Nothing Then Exit Function
    If rng.Cells.CountLarge = 1 Then
        singleCell(1, 1) = rng.Value2
        SafeGetRangeValue2D = singleCell
    Else
        SafeGetRangeValue2D = rng.Value2
    End If
End Function

' -----------------------------------------------------------------------------
' Updates or clears the Excel Status Bar cleanly.
' -----------------------------------------------------------------------------
Public Sub WriteStatusToast(Optional ByVal messageText As String = vbNullString)
    On Error Resume Next
    If Len(messageText) = 0 Then
        Application.StatusBar = False
    Else
        Application.DisplayStatusBar = True
        Application.StatusBar = messageText
    End If
    On Error GoTo 0
End Sub

' -----------------------------------------------------------------------------
' Private helpers for safe Calculation property access (no open workbook edge).
' -----------------------------------------------------------------------------
Private Function CaptureCalculationSafe() As XlCalculation
    On Error GoTo Fallback
    CaptureCalculationSafe = Application.Calculation
    Exit Function
Fallback:
    CaptureCalculationSafe = xlCalculationAutomatic
End Function

Private Sub SetCalculationSafe(ByVal calcMode As XlCalculation)
    On Error Resume Next
    Application.Calculation = calcMode
    On Error GoTo 0
End Sub
