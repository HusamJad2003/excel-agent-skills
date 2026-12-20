# Custom Ribbon XML (`customUI14.xml`) Engineering Guide

Build a branded, native **Company App Ribbon Tab** inside `.xlsm` or `.xlam` add-ins using **`customUI/customUI14.xml`** — zero third-party installers required!

**Sources:** *Create A Custom Ribbon In Excel From Scratch With VBA* (Excel For Freelancers — `51,250` views, https://www.youtube.com/watch?v=yCtgmJCHOAU); *Learn How To Create Your First Custom Ribbon Toolbar In Excel* (`25,476` views, https://www.youtube.com/watch?v=WM8Smy-FpEc); *Free Custom Ribbon Designer for Excel: Build Your Own Tab, No XML* (`7,019` views, https://www.youtube.com/watch?v=mYELN142rYo).

---

## 1. `.xlsm` Package Anatomy for Custom Ribbon

An Excel `.xlsm` file is a standard ZIP archive. To load a Custom Ribbon tab in **Excel 2010–365**:
1. **Close Excel completely** and back up `CompanyApp.xlsm` → `CompanyApp_BACKUP.xlsm`.
2. Add file **`customUI/customUI14.xml`** (UTF-8 encoded, no BOM).
3. Register the relationship inside **`_rels/.rels`**.
4. Place matching `Public Sub` callbacks inside a **standard `.bas` module** (NOT a Sheet module or `ThisWorkbook`).
5. **Recommended Editor:** *Office RibbonX Editor* (free open-source GitHub tool) — validates XML schema and handles `_rels/.rels` automatically!

---

## 2. Production `customUI/customUI14.xml` Starter Template

Notice `insertBeforeMso="TabHome"` puts your Company tab **first**, and pure-ASCII IDs guarantee locale safety. For multilingual labels (Arabic/French/EN), use `getLabel="rbn_GetLabel"` dynamic callbacks pointing to `tbl_i18n`!

```xml
<?xml version="1.0" encoding="UTF-8"?>
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"
          onLoad="rbn_OnLoad">
  <ribbon startFromScratch="false">
    <tabs>
      <tab id="tabCompanyApp" label="Company App" insertBeforeMso="TabHome">

        <group id="grpNavigation" label="Navigation">
          <button id="btnNavHome" label="Home" size="large"
                  imageMso="GoHome" onAction="rbn_Navigate"/>
          <button id="btnNavDashboard" label="Dashboard" size="large"
                  imageMso="ChartInsert" onAction="rbn_Navigate"/>
          <button id="btnNavDataEntry" label="Data Entry" size="large"
                  imageMso="FormControlButton" onAction="rbn_Navigate"/>
          <button id="btnNavInventory" label="Inventory" size="normal"
                  imageMso="TableDesign" onAction="rbn_Navigate"/>
          <button id="btnNavAccounting" label="Accounting" size="normal"
                  imageMso="AccountingFormat" onAction="rbn_Navigate"/>
        </group>

        <group id="grpActions" label="Quick Actions">
          <button id="btnExportPDF" label="Export PDF" size="large"
                  imageMso="FileSaveAsPdfOrXps" onAction="rbn_ExportPDF"/>
          <button id="btnRefreshAll" label="Refresh Data" size="normal"
                  imageMso="RefreshAll" onAction="rbn_RefreshAll"/>
          <button id="btnToggleRTL" label="LTR / RTL" size="normal"
                  imageMso="RightToLeftDocument" onAction="rbn_ToggleRTL"/>
        </group>

        <group id="grpSystem" label="System">
          <toggleButton id="tglAppMode" label="App Mode" size="large"
                        imageMso="FullScreen"
                        getPressed="rbn_GetAppModePressed"
                        onAction="rbn_ToggleAppMode"/>
          <button id="btnRestoreUI" label="Restore Excel UI" size="normal"
                  imageMso="WindowRestore" onAction="rbn_RestoreUI"/>
        </group>

      </tab>
    </tabs>
  </ribbon>
</customUI>
```

> **WARNING on `startFromScratch="true"`:** Setting `startFromScratch="true"` hides **all** built-in Excel tabs (`Home`, `Insert`, `Data`, `Formulas`). ONLY use it for locked-down vertical apps with an explicit `Restore` fallback or separate admin build! Usually `startFromScratch="false"` with `insertBeforeMso="TabHome"` gives the best corporate UX.

---

## 3. `_rels/.rels` Relationship Entry

Add this `<Relationship>` element right before `</Relationships>` in `_rels/.rels`:

```xml
<Relationship
  Id="rIdCustomUI14"
  Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
  Target="customUI/customUI14.xml"/>
```

*(Verify `Id` is unique inside `_rels/.rels` — never collide with `rId1`, `rId2`, etc.!)*

---

## 4. Matching Standard VBA Module (`modRibbonCallbacks.bas`)

```vba
Option Explicit

Private mRibbon As IRibbonUI

Public Sub rbn_OnLoad(ByVal ribbon As IRibbonUI)
    Set mRibbon = ribbon
End Sub

Public Sub rbn_Navigate(ByVal control As IRibbonControl)
    Dim targetName As String
    ' "btnNavDashboard" -> "Dashboard"
    targetName = Mid$(control.ID, 7)
    On Error GoTo ErrHandler
    If ThisWorkbook.Worksheets(targetName).Visible = xlSheetVisible Then
        ThisWorkbook.Worksheets(targetName).Activate
    Else
        MsgBox "Module not enabled for your role.", vbExclamation
    End If
    Exit Sub
ErrHandler:
    MsgBox "Sheet not found: " & targetName, vbCritical
End Sub

Public Sub rbn_ExportPDF(ByVal control As IRibbonControl)
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=ThisWorkbook.Path & "\" & ActiveSheet.Name & "_" & _
                  Format$(Now, "yyyymmdd_hhnn") & ".pdf", _
        Quality:=xlQualityStandard, OpenAfterPublish:=True
End Sub

Public Sub rbn_RefreshAll(ByVal control As IRibbonControl)
    ThisWorkbook.RefreshAll
End Sub

Public Sub rbn_ToggleRTL(ByVal control As IRibbonControl)
    ActiveSheet.DisplayRightToLeft = Not ActiveSheet.DisplayRightToLeft
End Sub

Public Sub rbn_GetAppModePressed(ByVal control As IRibbonControl, ByRef returnedVal As Variant)
    returnedVal = (Not Application.DisplayFormulaBar)
End Sub

Public Sub rbn_ToggleAppMode(ByVal control As IRibbonControl, ByVal pressed As Boolean)
    Application.DisplayFormulaBar = Not pressed
    ActiveWindow.DisplayHeadings = Not pressed
    ActiveWindow.DisplayWorkbookTabs = Not pressed
    ActiveWindow.DisplayGridlines = False
    If Not mRibbon Is Nothing Then mRibbon.InvalidateControl control.ID
End Sub

Public Sub rbn_RestoreUI(ByVal control As IRibbonControl)
    Application.DisplayFormulaBar = True
    ActiveWindow.DisplayHeadings = True
    ActiveWindow.DisplayWorkbookTabs = True
    ActiveWindow.DisplayFullScreen = False
    If Not mRibbon Is Nothing Then mRibbon.Invalidate
End Sub
```

**Tip:** If you want **zero Ribbon callback errors on Mac Excel** or files without `Office` reference, check `File > Options > Advanced > General > Show add-in user interface errors` while developing — turn it **ON** during QA so XML/signature bugs surface immediately!

---

## 5. Useful Built-In `imageMso` Icons

| Purpose | `imageMso` Name | Purpose | `imageMso` Name |
| :--- | :--- | :--- | :--- |
| Home / Hub | `GoHome` | Save / Submit | `FileSave` |
| Chart / KPI | `ChartInsert` | Print / Preview | `FilePrintPreview` |
| Data Entry Form | `FormControlButton` | PDF Export | `FileSaveAsPdfOrXps` |
| Table / Stock | `TableDesign` | Refresh | `RefreshAll` |
| Accounting / Coin | `AccountingFormat` | Security / Lock | `Lock` |
| Search / Lookup | `FindDialog` | RTL Toggle | `RightToLeftDocument` |
| Settings / Gear | `ControlProperties` | Restore Window | `WindowRestore` |

---

## 6. Debugging Checklist When Custom Tab Fails to Appear
1. **Enable UI error alerts:** `File > Options > Advanced > General > Show add-in user interface errors`.
2. **Wrong XML namespace:** Must be `http://schemas.microsoft.com/office/2009/07/customui` for `customUI14.xml` (2010–365).
3. **Callback signature mismatch:** Every `button` callback MUST take `(control As IRibbonControl)`; `toggleButton` takes `(control As IRibbonControl, pressed As Boolean)`.
4. **Wrong module type:** Callbacks fail silently or error if placed in `Sheet1` or `ThisWorkbook` instead of a standard `.bas` module.
5. **Macros disabled / Mark-of-the-Web:** Unblock downloaded `.xlsm` (`Right-click > Properties > Unblock`) or place in a **Trusted Location**.
6. **File saved as `.xlsx`:** `.xlsx` strips VBA — Ribbon loads, buttons fail! Always keep `.xlsm` or `.xlam`.
