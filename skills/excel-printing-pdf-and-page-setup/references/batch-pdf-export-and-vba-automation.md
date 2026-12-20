# Batch PDF Export, VBA Automation & `openpyxl` Page Setup

Reliable, pixel-clean PDF export from Excel Desktop, **one-click invoice/statement batch PDFs via VBA**, and **headless `openpyxl` print configuration**. Pairs directly with [`modExportPDF.bas`](../../../templates/vba_modules/modExportPDF.bas).

**Sources:** *How to PROPERLY Convert Excel to PDF* (Leila Gharani — `561,337` views, https://www.youtube.com/watch?v=5hD5xqokDeQ); *Automate Invoices in Excel (1-Click Export as PDF)* (Kenji Explains — `374,025` views, https://www.youtube.com/watch?v=vbu4YOpE7QQ); *Header And Footer In Excel: Automate Every Sheet + Logo With VBA* (Excel For Freelancers — `8,940` views, https://www.youtube.com/watch?v=kzUcJ8ix1ss).

---

## 1. Manual Best-Practice Excel-to-PDF Export

- Use **`File > Export > Create PDF/XPS Document`** (NOT "Microsoft Print to PDF"!) — preserves **hyperlinks**, **vector chart crispness**, **searchable text**, and **exact sheet page setup**!
- Click **`Options...`** inside the Save dialog to export **`Active sheet(s)`**, **`Selection`**, or **`Entire workbook`**, and set `Optimize for: Standard (publishing online and printing)` (avoid `Minimum size` if embedding charts/logos).
- **Avoid broken DPI:** Keep workbook zoom at `100%` before exporting dashboards with embedded shapes or Camera Tool pictures.

---

## 2. Production VBA: 1-Click PDF Export & Batch Loop (`ASCII-Safe`)

```vba
Option Explicit

Public Function SafeFileName(ByVal rawName As String) As String
    Dim badChars As Variant, ch As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    SafeFileName = Trim$(rawName)
    For Each ch In badChars
        SafeFileName = Replace$(SafeFileName, CStr(ch), "_")
    Next ch
End Function

Public Sub ExportSheetToPDF(ByVal ws As Worksheet, _
                            ByVal outputFolder As String, _
                            ByVal fileBaseName As String, _
                            ByVal landscapeMode As Boolean, _
                            ByVal fitOnePageTall As Boolean, _
                            Optional ByVal openAfter As Boolean = False)
    Dim outPath As String
    On Error GoTo ErrHandler

    If Right$(outputFolder, 1) <> "\" Then outputFolder = outputFolder & "\"
    If Dir$(outputFolder, vbDirectory) = "" Then MkDir outputFolder

    outPath = outputFolder & SafeFileName(fileBaseName) & ".pdf"

    Application.PrintCommunication = False
    With ws.PageSetup
        .Orientation = IIf(landscapeMode, xlLandscape, xlPortrait)
        .PaperSize = xlPaperA4         ' xlPaperLetter (1) for US/CA
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = IIf(fitOnePageTall, 1, False)
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.4)
    End With
    Application.PrintCommunication = True

    ws.ExportAsFixedFormat Type:=xlTypePDF, _
                           Filename:=outPath, _
                           Quality:=xlQualityStandard, _
                           IncludeDocProperties:=True, _
                           IgnorePrintAreas:=False, _
                           OpenAfterPublish:=openAfter
    Exit Sub

ErrHandler:
    Application.PrintCommunication = True
    MsgBox "PDF export failed: " & Err.Description, vbCritical, "PDF Export"
End Sub
```

**Why `Application.PrintCommunication = False` Matters:** Setting `PageSetup` properties without wrapping in `PrintCommunication = False` queries the Windows printer driver on *every single line*, making batch loops 10×–30× slower!

### Batch Invoice / Employee Payslip Loop Pattern
1. Keep one master **`InvoiceTemplate`** sheet driven by a single selector cell (`B3` = Invoice ID / Employee ID) using `XLOOKUP`/`INDEX-MATCH`.
2. Loop over your unique ID column in `tbl_Invoices`:
   - Set `wsTpl.Range("B3").Value = invId`
   - Call `wsTpl.Calculate` (Wait for formulas & `DoEvents` if charts refresh!)
   - Call `ExportSheetToPDF wsTpl, baseFolder, "INV_" & invId & "_" & Format$(Date, "yyyymmdd"), False, True, False`
3. Handle **OneDrive/SharePoint paths safely**: when `ThisWorkbook.Path` starts with `https://`, prompt the user with `Application.FileDialog(msoFileDialogFolderPicker)` or write to `Environ$("USERPROFILE") & "\Downloads\PDF_Exports\"` — NEVER concatenate `https://...\` directly!

---

## 3. `openpyxl` Headless Print & PDF Setup (A4 / Letter / Fit-to-Page)

```python
from openpyxl.worksheet.page import PageMargins

def configure_print(ws, *, landscape=True, paper="A4", fit_tall=1, print_area=None, repeat_rows=None):
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4 if paper == "A4" else ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True  # REQUIRED or Excel ignores fitToWidth/Height!
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_tall  # 1 = Fit Sheet on 1 Page; 0 = Fit All Columns (auto tall)
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.4, bottom=0.4, header=0.2, footer=0.2)
    if print_area:
        ws.print_area = print_area
    if repeat_rows:
        ws.print_title_rows = repeat_rows  # e.g., "1:2"
    ws.oddFooter.right.text = "Page &P of &N"
    ws.oddFooter.left.text = "&F"
```

> **Classic `openpyxl` Trap:** Setting `fitToWidth = 1` **without** `ws.sheet_properties.pageSetUpPr.fitToPage = True` causes Excel to ignore scaling completely and revert to `100%`!

---

## 4. Automated Visual Verification via Windows Excel COM (`try/finally`)

Always verify rendered PDFs/PNGs using native Excel (LibreOffice can misplace Arabic RTL sidebars or shrink charts slightly):

```powershell
# Safe Excel COM -> PDF export (zero orphaned EXCEL.EXE)
$excel = $null; $wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open((Resolve-Path $xlsxPath).Path, 0, $true)
    $wb.ExportAsFixedFormat(0, $pdfPath)  # 0 = xlTypePDF
} finally {
    if ($wb) { $wb.Close($false); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null }
    if ($excel) { $excel.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
```
Check rendered pages visually for `%PDF-`, zero `#REF!`/`#NAME?`/`###`, balanced margins, and crisp Arabic ligatures.
