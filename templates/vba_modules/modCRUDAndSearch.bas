Attribute VB_Name = "modCRUDAndSearch"
Option Explicit

' =============================================================================
' Module:  modCRUDAndSearch
' Purpose: ListObject (Excel Table) backed CRUD engine + Variant-array bulk
'          live search returning ListBox-ready 2D arrays + UTF-8 CSV exporter
'          (Arabic/Unicode safe via late-bound ADODB.Stream).
' Depends: modErrorAndSpeed.bas
' Notes:   Pure ASCII source (CP1252/CP1256/UTF-8 import-safe).
'          Zero external VBA references required (all late-bound).
' =============================================================================

' -----------------------------------------------------------------------------
' Computes next sequential ID (e.g. "REC-0001") by scanning idColIndex in bulk.
' -----------------------------------------------------------------------------
Public Function GetNextTableID(ByVal lo As ListObject, _
                               Optional ByVal idColIndex As Long = 1, _
                               Optional ByVal prefix As String = "REC-", _
                               Optional ByVal minDigits As Long = 4) As String
    Dim arr As Variant
    Dim r As Long
    Dim rawID As String
    Dim numPart As String
    Dim parsed As Long
    Dim maxNum As Long

    On Error GoTo ErrHandler
    If lo Is Nothing Then Exit Function
    If idColIndex < 1 Or idColIndex > lo.ListColumns.Count Then Exit Function

    If Not lo.DataBodyRange Is Nothing Then
        arr = SafeGetRangeValue2D(lo.ListColumns(idColIndex).DataBodyRange)
        For r = 1 To UBound(arr, 1)
            rawID = Trim$(CStr(arr(r, 1)))
            If Len(prefix) > 0 Then
                If StrComp(Left$(rawID, Len(prefix)), prefix, vbTextCompare) = 0 Then
                    numPart = Mid$(rawID, Len(prefix) + 1)
                Else
                    numPart = vbNullString
                End If
            Else
                numPart = rawID
            End If

            If Len(numPart) > 0 And IsNumeric(numPart) Then
                parsed = CLng(Val(numPart))
                If parsed > maxNum Then maxNum = parsed
            End If
        Next r
    End If

    GetNextTableID = prefix & Right$(String$(minDigits, "0") & CStr(maxNum + 1), _
                                     IIf(Len(CStr(maxNum + 1)) > minDigits, Len(CStr(maxNum + 1)), minDigits))
    Exit Function

ErrHandler:
    LogError "modCRUDAndSearch.GetNextTableID", Err.Number, Err.Description, prefix
    GetNextTableID = vbNullString
End Function

' -----------------------------------------------------------------------------
' Inserts one new row into a ListObject in a single bulk array write.
' If rowValues(idCol) is blank, auto-generates next ID with idPrefix.
' Returns the saved record ID on success, or vbNullString on error.
' -----------------------------------------------------------------------------
Public Function InsertTableRecord(ByVal lo As ListObject, _
                                  ByVal rowValues As Variant, _
                                  Optional ByVal idColIndex As Long = 1, _
                                  Optional ByVal idPrefix As String = "REC-") As String
    Const PROC_NAME As String = "modCRUDAndSearch.InsertTableRecord"
    Dim colCount As Long
    Dim rowOut() As Variant
    Dim srcIdx As Long
    Dim c As Long
    Dim lr As ListRow
    Dim assignedID As String

    On Error GoTo ErrHandler
    If lo Is Nothing Then Exit Function
    colCount = lo.ListColumns.Count
    ReDim rowOut(1 To 1, 1 To colCount)

    If IsArray(rowValues) Then
        srcIdx = LBound(rowValues)
        For c = 1 To colCount
            If srcIdx <= UBound(rowValues) Then
                rowOut(1, c) = rowValues(srcIdx)
                srcIdx = srcIdx + 1
            Else
                rowOut(1, c) = vbNullString
            End If
        Next c
    End If

    If idColIndex >= 1 And idColIndex <= colCount Then
        assignedID = Trim$(CStr(rowOut(1, idColIndex)))
        If Len(assignedID) = 0 Then
            assignedID = GetNextTableID(lo, idColIndex, idPrefix)
            rowOut(1, idColIndex) = assignedID
        End If
    End If

    EnterFastMode disableCalculation:=False, showWaitCursor:=False
    Set lr = lo.ListRows.Add(AlwaysInsert:=True)
    lr.Range.Resize(1, colCount).Value2 = rowOut
    InsertTableRecord = assignedID

CleanExit:
    ExitFastMode
    Exit Function

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, lo.Name, showDialog:=False
    InsertTableRecord = vbNullString
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Finds 1-based ListRows index for recordID via bulk Variant scan (0 if absent).
' -----------------------------------------------------------------------------
Public Function FindRecordRowIndex(ByVal lo As ListObject, _
                                   ByVal recordID As String, _
                                   Optional ByVal idColIndex As Long = 1) As Long
    Dim arr As Variant
    Dim r As Long
    Dim target As String

    On Error GoTo ErrHandler
    target = Trim$(recordID)
    If lo Is Nothing Or Len(target) = 0 Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    If idColIndex < 1 Or idColIndex > lo.ListColumns.Count Then Exit Function

    arr = SafeGetRangeValue2D(lo.ListColumns(idColIndex).DataBodyRange)
    For r = 1 To UBound(arr, 1)
        If StrComp(Trim$(CStr(arr(r, 1))), target, vbTextCompare) = 0 Then
            FindRecordRowIndex = r
            Exit Function
        End If
    Next r
    Exit Function

ErrHandler:
    LogError "modCRUDAndSearch.FindRecordRowIndex", Err.Number, Err.Description, recordID
    FindRecordRowIndex = 0
End Function

' -----------------------------------------------------------------------------
' Reads one record by ID and returns a 1-based 1D Variant array (or Empty).
' -----------------------------------------------------------------------------
Public Function ReadTableRecord(ByVal lo As ListObject, _
                                ByVal recordID As String, _
                                Optional ByVal idColIndex As Long = 1) As Variant
    Dim rowIdx As Long
    Dim row2D As Variant
    Dim colCount As Long
    Dim out1D() As Variant
    Dim c As Long

    On Error GoTo ErrHandler
    rowIdx = FindRecordRowIndex(lo, recordID, idColIndex)
    If rowIdx = 0 Then Exit Function

    colCount = lo.ListColumns.Count
    row2D = SafeGetRangeValue2D(lo.ListRows(rowIdx).Range)
    ReDim out1D(1 To colCount)
    For c = 1 To colCount
        out1D(c) = row2D(1, c)
    Next c

    ReadTableRecord = out1D
    Exit Function

ErrHandler:
    LogError "modCRUDAndSearch.ReadTableRecord", Err.Number, Err.Description, recordID
End Function

' -----------------------------------------------------------------------------
' Updates an existing record matched by recordID in one bulk array write.
' Preserves recordID in idColIndex if rowValues leaves it blank.
' -----------------------------------------------------------------------------
Public Function UpdateTableRecord(ByVal lo As ListObject, _
                                  ByVal recordID As String, _
                                  ByVal rowValues As Variant, _
                                  Optional ByVal idColIndex As Long = 1) As Boolean
    Const PROC_NAME As String = "modCRUDAndSearch.UpdateTableRecord"
    Dim rowIdx As Long
    Dim colCount As Long
    Dim rowOut() As Variant
    Dim srcIdx As Long
    Dim c As Long

    On Error GoTo ErrHandler
    rowIdx = FindRecordRowIndex(lo, recordID, idColIndex)
    If rowIdx = 0 Then Exit Function

    colCount = lo.ListColumns.Count
    ReDim rowOut(1 To 1, 1 To colCount)
    srcIdx = LBound(rowValues)
    For c = 1 To colCount
        If srcIdx <= UBound(rowValues) Then
            rowOut(1, c) = rowValues(srcIdx)
            srcIdx = srcIdx + 1
        Else
            rowOut(1, c) = vbNullString
        End If
    Next c

    If idColIndex >= 1 And idColIndex <= colCount Then
        If Len(Trim$(CStr(rowOut(1, idColIndex)))) = 0 Then
            rowOut(1, idColIndex) = recordID
        End If
    End If

    EnterFastMode disableCalculation:=False, showWaitCursor:=False
    lo.ListRows(rowIdx).Range.Resize(1, colCount).Value2 = rowOut
    UpdateTableRecord = True

CleanExit:
    ExitFastMode
    Exit Function

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, recordID, showDialog:=False
    UpdateTableRecord = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Deletes one table record matched by recordID. Returns True if deleted.
' -----------------------------------------------------------------------------
Public Function DeleteTableRecord(ByVal lo As ListObject, _
                                  ByVal recordID As String, _
                                  Optional ByVal idColIndex As Long = 1) As Boolean
    Const PROC_NAME As String = "modCRUDAndSearch.DeleteTableRecord"
    Dim rowIdx As Long

    On Error GoTo ErrHandler
    rowIdx = FindRecordRowIndex(lo, recordID, idColIndex)
    If rowIdx = 0 Then Exit Function

    EnterFastMode disableCalculation:=False, showWaitCursor:=False
    lo.ListRows(rowIdx).Delete
    DeleteTableRecord = True

CleanExit:
    ExitFastMode
    Exit Function

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, recordID, showDialog:=False
    DeleteTableRecord = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Bulk live search across all columns (searchColIndex = 0) or one column.
' Returns a 1-based 2D Variant array sized (1..hits, 1..cols) suitable for
' direct assignment to UserForm ListBox.List (returns Empty if zero matches).
' -----------------------------------------------------------------------------
Public Function SearchTableRecords(ByVal lo As ListObject, _
                                   ByVal queryText As String, _
                                   Optional ByVal searchColIndex As Long = 0, _
                                   Optional ByVal caseSensitive As Boolean = False) As Variant
    Dim src As Variant
    Dim totalRows As Long
    Dim totalCols As Long
    Dim matchIdx() As Long
    Dim hitCount As Long
    Dim r As Long, c As Long
    Dim cStart As Long, cEnd As Long
    Dim needle As String
    Dim cmpMode As VbCompareMethod
    Dim isHit As Boolean
    Dim outArr() As Variant

    On Error GoTo ErrHandler
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    src = SafeGetRangeValue2D(lo.DataBodyRange)
    totalRows = UBound(src, 1)
    totalCols = UBound(src, 2)
    needle = Trim$(queryText)

    If Len(needle) = 0 Then
        SearchTableRecords = src
        Exit Function
    End If

    If searchColIndex >= 1 And searchColIndex <= totalCols Then
        cStart = searchColIndex
        cEnd = searchColIndex
    Else
        cStart = 1
        cEnd = totalCols
    End If

    cmpMode = IIf(caseSensitive, vbBinaryCompare, vbTextCompare)
    ReDim matchIdx(1 To totalRows)

    For r = 1 To totalRows
        isHit = False
        For c = cStart To cEnd
            If Not IsError(src(r, c)) Then
                If InStr(1, CStr(src(r, c)), needle, cmpMode) > 0 Then
                    isHit = True
                    Exit For
                End If
            End If
        Next c
        If isHit Then
            hitCount = hitCount + 1
            matchIdx(hitCount) = r
        End If
    Next r

    If hitCount = 0 Then Exit Function

    ReDim outArr(1 To hitCount, 1 To totalCols)
    For r = 1 To hitCount
        For c = 1 To totalCols
            outArr(r, c) = src(matchIdx(r), c)
        Next c
    Next r

    SearchTableRecords = outArr
    Exit Function

ErrHandler:
    LogError "modCRUDAndSearch.SearchTableRecords", Err.Number, Err.Description, queryText
End Function

' -----------------------------------------------------------------------------
' Loads up to maxRows from a ListObject as a 2D Variant array for ListBox UI.
' -----------------------------------------------------------------------------
Public Function LoadTableToListboxArray(ByVal lo As ListObject, _
                                        Optional ByVal maxRows As Long = 5000) As Variant
    Dim src As Variant
    Dim totalRows As Long
    Dim totalCols As Long
    Dim capRows As Long
    Dim r As Long, c As Long
    Dim outArr() As Variant

    On Error GoTo ErrHandler
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    src = SafeGetRangeValue2D(lo.DataBodyRange)
    totalRows = UBound(src, 1)
    totalCols = UBound(src, 2)

    If maxRows <= 0 Or totalRows <= maxRows Then
        LoadTableToListboxArray = src
        Exit Function
    End If

    capRows = maxRows
    ReDim outArr(1 To capRows, 1 To totalCols)
    For r = 1 To capRows
        For c = 1 To totalCols
            outArr(r, c) = src(r, c)
        Next c
    Next r

    LoadTableToListboxArray = outArr
    Exit Function

ErrHandler:
    LogError "modCRUDAndSearch.LoadTableToListboxArray", Err.Number, Err.Description, lo.Name
End Function

' -----------------------------------------------------------------------------
' Exports a 2D Variant array to RFC-4180 CSV encoded in UTF-8 via ADODB.Stream.
' Preserves Arabic, Turkish, CJK, and European diacritics cleanly.
' -----------------------------------------------------------------------------
Public Function WriteArrayUTF8CSV(ByVal data2D As Variant, _
                                   ByVal outputPath As String, _
                                   Optional ByVal delimiter As String = ",", _
                                   Optional ByVal includeHeaders As Variant) As Boolean
    Const PROC_NAME As String = "modCRUDAndSearch.WriteArrayUTF8CSV"
    Dim stm As Object
    Dim r As Long, c As Long
    Dim lineBuf As String
    Dim hdr As Long
    Dim cellText As String

    On Error GoTo ErrHandler
    If Not IsArray(data2D) Or Len(Trim$(outputPath)) = 0 Then Exit Function

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2              ' adTypeText
    stm.Charset = "utf-8"
    stm.LineSeparator = -1    ' adCRLF
    stm.Open

    If Not IsMissing(includeHeaders) Then
        If IsArray(includeHeaders) Then
            lineBuf = vbNullString
            For hdr = LBound(includeHeaders) To UBound(includeHeaders)
                If hdr > LBound(includeHeaders) Then lineBuf = lineBuf & delimiter
                lineBuf = lineBuf & EscapeCsvField(CStr(includeHeaders(hdr)), delimiter)
            Next hdr
            stm.WriteText lineBuf, 1 ' adWriteLine
        End If
    End If

    For r = LBound(data2D, 1) To UBound(data2D, 1)
        lineBuf = vbNullString
        For c = LBound(data2D, 2) To UBound(data2D, 2)
            If c > LBound(data2D, 2) Then lineBuf = lineBuf & delimiter
            If IsError(data2D(r, c)) Or IsEmpty(data2D(r, c)) Or IsNull(data2D(r, c)) Then
                cellText = vbNullString
            Else
                cellText = CStr(data2D(r, c))
            End If
            lineBuf = lineBuf & EscapeCsvField(cellText, delimiter)
        Next c
        stm.WriteText lineBuf, 1
    Next r

    stm.SaveToFile outputPath, 2 ' adSaveCreateOverWrite
    stm.Close
    Set stm = Nothing
    WriteArrayUTF8CSV = True
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    Set stm = Nothing
    On Error GoTo 0
    LogError PROC_NAME, Err.Number, Err.Description, outputPath
    WriteArrayUTF8CSV = False
End Function

' -----------------------------------------------------------------------------
' RFC-4180 field escaper.
' -----------------------------------------------------------------------------
Private Function EscapeCsvField(ByVal rawText As String, ByVal delimiter As String) As String
    Dim needsQuote As Boolean
    needsQuote = (InStr(1, rawText, delimiter, vbBinaryCompare) > 0) Or _
                 (InStr(1, rawText, """", vbBinaryCompare) > 0) Or _
                 (InStr(1, rawText, vbCr, vbBinaryCompare) > 0) Or _
                 (InStr(1, rawText, vbLf, vbBinaryCompare) > 0)
    If needsQuote Then
        EscapeCsvField = """" & Replace(rawText, """", """""") & """"
    Else
        EscapeCsvField = rawText
    End If
End Function
