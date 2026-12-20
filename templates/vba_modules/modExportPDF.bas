Attribute VB_Name = "modExportPDF"
Option Explicit

' =============================================================================
' Module:  modExportPDF
' Purpose: Clean A4 / Letter 1-page PDF exporter with filename sanitization,
'          safe folder creation (FileSystemObject), ISO-timestamped filenames,
'          PrintCommunication batching, receipt range export, and multi-sheet
'          export with mandatory Ungroup safeguard.
' Depends: modErrorAndSpeed.bas
' Notes:   Pure ASCII source (CP1252/CP1256/UTF-8 import-safe).
'          Zero external VBA references required (all late-bound).
' =============================================================================

Public Enum PdfPaperPreset
    pdfPaperA4 = 1
    pdfPaperLetter = 2
End Enum

' -----------------------------------------------------------------------------
' Strips Windows-invalid filename characters and control chars; caps at 120.
' -----------------------------------------------------------------------------
Public Function SanitizeFileName(ByVal rawName As String, _
                                 Optional ByVal fallbackName As String = "Export") As String
    Dim cleaned As String
    Dim i As Long
    Dim ch As String
    Dim codeVal As Long

    cleaned = Trim$(rawName)
    For i = 1 To Len(cleaned)
        ch = Mid$(cleaned, i, 1)
        codeVal = AscW(ch)
        If codeVal >= 0 And codeVal < 32 Then
            Mid$(cleaned, i, 1) = "_"
        ElseIf InStr(1, "\/:*?""<>|", ch, vbBinaryCompare) > 0 Then
            Mid$(cleaned, i, 1) = "_"
        End If
    Next i

    Do While InStr(1, cleaned, "__", vbBinaryCompare) > 0
        cleaned = Replace(cleaned, "__", "_")
    Loop

    Do While Len(cleaned) > 0 And (Right$(cleaned, 1) = "." Or Right$(cleaned, 1) = " ")
        cleaned = Left$(cleaned, Len(cleaned) - 1)
    Loop

    cleaned = Trim$(cleaned)
    If Len(cleaned) = 0 Then cleaned = fallbackName
    If Len(cleaned) > 120 Then cleaned = Left$(cleaned, 120)

    SanitizeFileName = cleaned
End Function

' -----------------------------------------------------------------------------
' Checks folder existence safely via FileSystemObject (Unicode-safe).
' -----------------------------------------------------------------------------
Public Function FolderExistsSafe(ByVal folderPath As String) As Boolean
    Dim fso As Object
    On Error GoTo ErrHandler
    If Len(Trim$(folderPath)) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    FolderExistsSafe = fso.FolderExists(folderPath)
    Exit Function
ErrHandler:
    FolderExistsSafe = False
End Function

' -----------------------------------------------------------------------------
' Creates nested folders recursively if missing. Rejects blank or ".." paths.
' -----------------------------------------------------------------------------
Public Function EnsureOutputFolder(ByVal folderPath As String) As Boolean
    Dim fso As Object
    Dim normalized As String
    Dim parentDir As String

    On Error GoTo ErrHandler
    normalized = Trim$(folderPath)
    If Len(normalized) = 0 Then Exit Function
    If InStr(1, normalized, "..", vbBinaryCompare) > 0 Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(normalized) Then
        EnsureOutputFolder = True
        Exit Function
    End If

    ' Strip trailing separator before climbing parent chain.
    If Right$(normalized, 1) = Application.PathSeparator And Len(normalized) > 3 Then
        normalized = Left$(normalized, Len(normalized) - 1)
    End If

    parentDir = fso.GetParentFolderName(normalized)
    If Len(parentDir) > 0 And Not fso.FolderExists(parentDir) Then
        If Not EnsureOutputFolder(parentDir) Then Exit Function
    End If

    If Not fso.FolderExists(normalized) Then
        fso.CreateFolder normalized
    End If
    EnsureOutputFolder = fso.FolderExists(normalized)
    Exit Function

ErrHandler:
    LogError "modExportPDF.EnsureOutputFolder", Err.Number, Err.Description, folderPath
    EnsureOutputFolder = False
End Function

' -----------------------------------------------------------------------------
' Builds an ISO-sortable timestamped PDF output path.
' -----------------------------------------------------------------------------
Public Function BuildTimestampedPdfPath(ByVal folderPath As String, _
                                        ByVal baseName As String, _
                                        Optional ByVal includeTime As Boolean = True) As String
    Dim sep As String
    Dim cleanFolder As String
    Dim cleanBase As String
    Dim stamp As String

    sep = Application.PathSeparator
    cleanFolder = Trim$(folderPath)
    If Len(cleanFolder) > 0 And Right$(cleanFolder, 1) <> sep Then
        cleanFolder = cleanFolder & sep
    End If

    cleanBase = SanitizeFileName(baseName, "Report")
    If includeTime Then
        stamp = Format$(Now, "yyyy-mm-dd_hhnnss")
    Else
        stamp = Format$(Now, "yyyy-mm-dd")
    End If

    BuildTimestampedPdfPath = cleanFolder & cleanBase & "_" & stamp & ".pdf"
End Function

' -----------------------------------------------------------------------------
' Applies clean 1-page-wide A4 or Letter PageSetup using PrintCommunication=False
' for speed. Set fitTallPages = 0 for multi-page height with repeating headers.
' -----------------------------------------------------------------------------
Public Function ConfigureOnePageSetup(ByVal ws As Worksheet, _
                                      Optional ByVal paperPreset As PdfPaperPreset = pdfPaperA4, _
                                      Optional ByVal isLandscape As Boolean = False, _
                                      Optional ByVal printAreaAddress As String = vbNullString, _
                                      Optional ByVal fitTallPages As Long = 1, _
                                      Optional ByVal repeatHeaderRows As String = vbNullString) As Boolean
    Const PROC_NAME As String = "modExportPDF.ConfigureOnePageSetup"
    Dim prevPrintComm As Boolean

    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Function

    prevPrintComm = Application.PrintCommunication
    Application.PrintCommunication = False

    With ws.PageSetup
        If paperPreset = pdfPaperLetter Then
            .PaperSize = xlPaperLetter
        Else
            .PaperSize = xlPaperA4
        End If

        .Orientation = IIf(isLandscape, xlLandscape, xlPortrait)
        .Zoom = False
        .FitToPagesWide = 1
        If fitTallPages <= 0 Then
            .FitToPagesTall = False
        Else
            .FitToPagesTall = fitTallPages
        End If

        .LeftMargin = Application.InchesToPoints(0.35)
        .RightMargin = Application.InchesToPoints(0.35)
        .TopMargin = Application.InchesToPoints(0.45)
        .BottomMargin = Application.InchesToPoints(0.45)
        .HeaderMargin = Application.InchesToPoints(0.2)
        .FooterMargin = Application.InchesToPoints(0.2)
        .CenterHorizontally = True
        .CenterVertically = False

        If Len(Trim$(printAreaAddress)) > 0 Then
            .PrintArea = printAreaAddress
        End If
        If Len(Trim$(repeatHeaderRows)) > 0 Then
            .PrintTitleRows = repeatHeaderRows
        End If
    End With

    ConfigureOnePageSetup = True

CleanExit:
    On Error Resume Next
    Application.PrintCommunication = prevPrintComm
    On Error GoTo 0
    Exit Function

ErrHandler:
    LogError PROC_NAME, Err.Number, Err.Description, ws.Name
    ConfigureOnePageSetup = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Exports one worksheet cleanly to a timestamped PDF file.
' Returns full output path on success, or vbNullString on failure.
' -----------------------------------------------------------------------------
Public Function ExportSheetToPDF(ByVal ws As Worksheet, _
                                 ByVal outputFolder As String, _
                                 ByVal baseName As String, _
                                 Optional ByVal paperPreset As PdfPaperPreset = pdfPaperA4, _
                                 Optional ByVal isLandscape As Boolean = False, _
                                 Optional ByVal printAreaAddress As String = vbNullString, _
                                 Optional ByVal fitTallPages As Long = 1, _
                                 Optional ByVal openAfterPublish As Boolean = False) As String
    Const PROC_NAME As String = "modExportPDF.ExportSheetToPDF"
    Dim fullPath As String
    Dim prevPrintArea As String

    On Error GoTo ErrHandler
    If ws Is Nothing Then Exit Function
    If ws.Visible <> xlSheetVisible Then
        LogError PROC_NAME, 1004, "Cannot export hidden worksheet.", ws.Name
        Exit Function
    End If

    If Not EnsureOutputFolder(outputFolder) Then
        LogError PROC_NAME, 76, "Output folder could not be created.", outputFolder
        Exit Function
    End If

    fullPath = BuildTimestampedPdfPath(outputFolder, baseName, includeTime:=True)
    prevPrintArea = ws.PageSetup.PrintArea

    EnterFastMode "Exporting PDF...", disableCalculation:=False, showWaitCursor:=True
    ConfigureOnePageSetup ws, paperPreset, isLandscape, printAreaAddress, fitTallPages

    ws.ExportAsFixedFormat Type:=xlTypePDF, _
                           Filename:=fullPath, _
                           Quality:=xlQualityStandard, _
                           IncludeDocProperties:=True, _
                           IgnorePrintAreas:=False, _
                           OpenAfterPublish:=openAfterPublish

    ExportSheetToPDF = fullPath

CleanExit:
    On Error Resume Next
    If Len(Trim$(printAreaAddress)) > 0 Then
        Application.PrintCommunication = False
        ws.PageSetup.PrintArea = prevPrintArea
        Application.PrintCommunication = True
    End If
    On Error GoTo 0
    ExitFastMode
    Exit Function

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, fullPath, showDialog:=True
    ExportSheetToPDF = vbNullString
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Exports a specific receipt/invoice range to a 1-page PDF and restores PrintArea.
' -----------------------------------------------------------------------------
Public Function ExportReceiptRangeToPDF(ByVal ws As Worksheet, _
                                        ByVal receiptRange As Range, _
                                        ByVal outputFolder As String, _
                                        ByVal receiptNumber As String, _
                                        Optional ByVal paperPreset As PdfPaperPreset = pdfPaperA4, _
                                        Optional ByVal openAfterPublish As Boolean = False) As String
    If ws Is Nothing Or receiptRange Is Nothing Then Exit Function
    ExportReceiptRangeToPDF = ExportSheetToPDF(ws, _
                                               outputFolder, _
                                               "Receipt_" & SanitizeFileName(receiptNumber, "INV"), _
                                               paperPreset, _
                                               isLandscape:=False, _
                                               printAreaAddress:=receiptRange.Address(External:=False), _
                                               fitTallPages:=1, _
                                               openAfterPublish:=openAfterPublish)
End Function

' -----------------------------------------------------------------------------
' Exports multiple visible sheets into ONE combined PDF, then ALWAYS ungroups.
' sheetNames: 1D array of tab names (e.g. Array("Home", "Dashboard")).
' -----------------------------------------------------------------------------
Public Function ExportMultipleSheetsToSinglePDF(ByVal wb As Workbook, _
                                                ByVal sheetNames As Variant, _
                                                ByVal outputFolder As String, _
                                                ByVal baseName As String, _
                                                Optional ByVal paperPreset As PdfPaperPreset = pdfPaperA4, _
                                                Optional ByVal isLandscape As Boolean = False, _
                                                Optional ByVal openAfterPublish As Boolean = False) As String
    Const PROC_NAME As String = "modExportPDF.ExportMultipleSheetsToSinglePDF"
    Dim fullPath As String
    Dim validNames() As String
    Dim countValid As Long
    Dim i As Long
    Dim ws As Worksheet
    Dim origActive As Worksheet

    On Error GoTo ErrHandler
    If wb Is Nothing Or Not IsArray(sheetNames) Then Exit Function
    If Not EnsureOutputFolder(outputFolder) Then Exit Function

    For i = LBound(sheetNames) To UBound(sheetNames)
        Set ws = SafeWorksheet(wb, CStr(sheetNames(i)))
        If Not ws Is Nothing Then
            If ws.Visible = xlSheetVisible Then
                countValid = countValid + 1
                ReDim Preserve validNames(1 To countValid)
                validNames(countValid) = ws.Name
                ConfigureOnePageSetup ws, paperPreset, isLandscape, vbNullString, 1
            End If
        End If
    Next i

    If countValid = 0 Then Exit Function
    If TypeOf wb.ActiveSheet Is Worksheet Then
        Set origActive = wb.ActiveSheet
    Else
        Set origActive = SafeWorksheet(wb, validNames(1))
    End If

    fullPath = BuildTimestampedPdfPath(outputFolder, baseName, includeTime:=True)

    EnterFastMode "Exporting multi-sheet PDF...", disableCalculation:=False, showWaitCursor:=True
    wb.Activate
    wb.Worksheets(validNames).Select Replace:=True

    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
                                    Filename:=fullPath, _
                                    Quality:=xlQualityStandard, _
                                    IncludeDocProperties:=True, _
                                    IgnorePrintAreas:=False, _
                                    OpenAfterPublish:=openAfterPublish

    ExportMultipleSheetsToSinglePDF = fullPath

CleanExit:
    ' CRITICAL: Always ungroup selected sheets so edits never overwrite tabs!
    On Error Resume Next
    If Not origActive Is Nothing Then
        origActive.Select Replace:=True
    ElseIf countValid > 0 Then
        wb.Worksheets(validNames(1)).Select Replace:=True
    End If
    On Error GoTo 0
    ExitFastMode
    Exit Function

ErrHandler:
    HandleError PROC_NAME, Err.Number, Err.Description, fullPath, showDialog:=True
    ExportMultipleSheetsToSinglePDF = vbNullString
    Resume CleanExit
End Function
