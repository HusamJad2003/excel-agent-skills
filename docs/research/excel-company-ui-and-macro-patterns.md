# Excel Company UI, RibbonX, Security & Macro Engineering Patterns

Verified technical engineering reference covering desktop-app-like Company Interfaces inside Microsoft Excel: hiding/customizing the Ribbon, `xlSheetVeryHidden` worksheet security, flat-UI UserForm styling, high-speed VBA architecture, Office Scripts vs. VBA parity, and Unicode/Arabic RTL engineering.

> **Official Documentation Basis:** Behaviors cross-checked against Microsoft Learn documentation (`RibbonX / customUI14.xml`, `XlSheetVisibility`, `Application.ExecuteExcel4Macro`, `Worksheet.DisplayRightToLeft`, `Scripting.Dictionary`, and `Office Scripts vs. VBA`). Companion blueprint: [`../guides/COMPANY_INTERFACE_UI_BLUEPRINT.md`](../guides/COMPANY_INTERFACE_UI_BLUEPRINT.md).

---

## 1. Hiding & Customizing the Excel Ribbon (Kiosk App Shell)

Two distinct mechanisms turn an Excel workbook into a distraction-free Company Application shell. Choose the right one based on permanence, distribution safety, and Excel-version compatibility.

### 1.1 Runtime Toggle via `ExecuteExcel4Macro` (Quick VBA Mode)

```vb
' Safe Kiosk Enter — always pair with RestoreChrome in Workbook_BeforeClose & CleanExit!
Public Sub EnterKioskChrome()
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",FALSE)"
    Application.DisplayFormulaBar = False
    Application.DisplayStatusBar = False
    With ActiveWindow
        .DisplayWorkbookTabs = False
        .DisplayHeadings = False
        .DisplayGridlines = False
        .DisplayHorizontalScrollBar = False
        .DisplayVerticalScrollBar = False
    End With
End Sub

Public Sub ExitKioskChrome()
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",TRUE)"
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    With ActiveWindow
        .DisplayWorkbookTabs = True
        .DisplayHeadings = True
        .DisplayGridlines = True
        .DisplayHorizontalScrollBar = True
        .DisplayVerticalScrollBar = True
    End With
End Sub
```

**Critical Engineering Traps:**
- **Global Session Bleed:** `SHOW.TOOLBAR("Ribbon", FALSE)` and `Application.DisplayFormulaBar = False` affect **all open Excel workbooks**, not just your app. Always restore chrome inside `Workbook_Deactivate` AND `Workbook_BeforeClose`, and re-apply inside `Workbook_Activate`.
- **Crash Recovery Escape Hatch:** Include a visible Admin button **and** a documented shortcut (e.g., `Ctrl+Shift+R`) calling `ExitKioskChrome` so users are never stranded if a workbook crashes mid-session.
- **Zero Auto-Run Fallback:** If macros are disabled on first open, the workbook still shows standard Excel chrome. Keep a visible navigation sidebar using `Ctrl+K` / hyperlink shapes so the workbook remains usable even without VBA!
- **Mac Reliability:** `ExecuteExcel4Macro "SHOW.TOOLBAR(...)"` is primarily reliable on Windows Excel; wrap UI calls in `On Error Resume Next` / `#If Mac Then` guards and provide an `ActiveWindow.DisplayHeadings = False` fallback.

### 1.2 Declarative Ribbon Replacement via `customUI14.xml` (RibbonX — Enterprise Mode)

Embedded inside the `.xlsm` / `.xlsb` ZIP archive at `customUI/customUI14.xml` (registered via `_rels/.rels` with relationship type `http://schemas.microsoft.com/office/2007/relationships/ui/extensibility`). Unlike `SHOW.TOOLBAR`, **RibbonX scopes automatically to the workbook window only** — switching to another open workbook immediately restores the user's normal Ribbon!

```xml
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"
          onLoad="Ribbon_OnLoad">
  <ribbon startFromScratch="true">
    <tabs>
      <tab id="tabCompanyApp" label="Company OS">
        <group id="grpNav" label="Navigation">
          <button id="btnHome" label="Home" size="large"
                  imageMso="Home" onAction="Nav_RibbonClick"/>
          <button id="btnDash" label="Dashboard" size="large"
                  imageMso="ChartInsert" onAction="Nav_RibbonClick"/>
          <button id="btnEntry" label="Data Entry" size="large"
                  imageMso="RecordsAddFromOutlook" onAction="Nav_RibbonClick"/>
        </group>
        <group id="grpExport" label="Reports">
          <button id="btnPDF" label="Export PDF" size="large"
                  imageMso="FileSaveAsPdfOrXps" onAction="Export_ActivePDF"/>
          <button id="btnExit" label="Admin Ribbon" size="normal"
                  imageMso="ShowRibbon" onAction="Admin_ToggleMode"/>
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
```

| Criterion | `ExecuteExcel4Macro "SHOW.TOOLBAR"` | `customUI14.xml` (`startFromScratch="true"`) |
| :--- | :--- | :--- |
| Scope | Application-wide (needs Activate/Deactivate hooks) | **Workbook-scoped automatically** |
| Needs VBA to render UI | Yes (runs on `Workbook_Open`) | XML renders automatically; callbacks use VBA |
| Risk of stranding user | Medium-High if workbook crashes | **Very Low** (closing workbook restores Excel) |
| Custom icons / `imageMso` | No (uses sheet shapes instead) | **Yes** (`imageMso` + custom PNGs in `customUI/images/`) |
| File editing tool | Built-in VBE | Office RibbonX Editor or Python `zipfile` patch |
| Mac support | Partial / inconsistent | Limited on Mac (`customUI14` subset) |
| Excel for the Web | Not supported | Not supported (falls back to Web Ribbon) |

---

## 2. Worksheet Security & `xlSheetVeryHidden` (`XlSheetVisibility`)

Microsoft's `XlSheetVisibility` enum exposes three states:

| Constant | Numeric Value | Visible in Sheet Tab Bar | Visible in `Right-Click > Unhide` Dialog | How to Reveal |
| :--- | :---: | :---: | :---: | :--- |
| `xlSheetVisible` | `-1` | Yes | N/A | Already visible |
| `xlSheetHidden` | `0` | No | **Yes** (any user can unhide) | Right-click tab -> Unhide |
| `xlSheetVeryHidden` | `2` | No | **No** | VBA code or VBE Properties pane (`F4`) |

### Security Honesty Rule (Mandatory)
**`xlSheetVeryHidden` + VBA Project Password is *tamper-deterrence*, NOT cryptographic security.** Excel files are ZIP archives (`sheetN.xml`), and determined users can inspect XML or bypass workbook passwords outside Excel.
- **USE** `xlSheetVeryHidden` to prevent accidental edits, enforce clean role-based UX (Clerk sees `DataEntry`; Manager sees `Dashboard` + `Inventory`; Admin sees `Users` + `AuditLog`), and hide `Calc`/`Raw`/`Archive` helper tabs.
- **NEVER** store real plaintext passwords, credit cards, national IDs, or sensitive PII inside hidden sheets as if Excel were a hardened SQL backend. Use a **salted hash check** for local UX role gating, and migrate true sensitive/multi-user workloads to SharePoint/Dataverse/Odoo/PostgreSQL.

**Golden Rule for `Workbook_BeforeClose`:** Always leave **at least one** sheet visible (`Login` or `Home`) — Excel raises runtime error `1004` if you attempt to hide the last visible worksheet!

---

## 3. Flat-UI UserForm Styling Patterns (Modern Desktop Look)

Default Excel VBA UserForms look like Windows 98 gray dialogs. Apply these verified design techniques to match a modern SaaS/ERP interface:

1. **Flat Surface Hierarchy (Zero Sunken 3D Borders):**
   - Form `BackColor`: `#F8FAFC` (`RGB(248, 250, 252)`) light canvas, or `#0F172A` (`RGB(15, 23, 42)`) dark sidebar panel inside a `Frame` with `SpecialEffect = fmSpecialEffectFlat` and `BorderStyle = fmBorderStyleNone`.
   - Input `TextBox` / `ComboBox`: `SpecialEffect = fmSpecialEffectFlat`, `BorderStyle = fmBorderStyleSingle`, `BorderColor = RGB(203, 213, 225)` (`#CBD5E1`), `BackColor = RGB(255, 255, 255)`.
2. **Label-Based Flat Buttons (Better Than `CommandButton`):**
   - Native `CommandButton` ignores crisp hover transitions and forces legacy 3D borders. Use a `Label` (or `Frame` + centered `Label` + icon `Label`) with `SpecialEffect = fmSpecialEffectFlat`, `BackColor = RGB(24, 92, 55)` (`#185C37` Excel Green), `ForeColor = vbWhite`, `Font = "Segoe UI", 10, Bold`.
   - Attach `MouseMove` micro-interactions to shift `BackColor` to `#107C41` (hover lift) and reset inside `UserForm_MouseMove` / sidebar container `MouseMove`.
3. **Frameless Borderless Splash/Login (Optional Windows-Only API):**
   - Use `#If VBA7 Then` with `Declare PtrSafe Function` (`FindWindowA`, `GetWindowLongPtrA`, `SetWindowLongPtrA`, `DrawMenuBar`) to hide the legacy title bar (`WS_CAPTION`). Guard strictly with `#If Not Mac Then` so Mac Excel compiles cleanly!
4. **Live Status Toast & Smooth Progress Bar:**
   - Place a docked `Label` (`lblToast`) at the bottom (`Height = 20`) switching background subtly: Success `#DCFCE7` / `#166534`, Warning `#FEF3C7` / `#92400E`, Error `#FEE2E2` / `#991B1B`.
   - Build a progress bar using two flat `Label`s (`lblTrack` `#E2E8F0` + `lblFill` `#185C37`) resizing `lblFill.Width = lblTrack.Width * pct` + `DoEvents` every N iterations (never every single row on 10,000+ rows).
5. **DPI & `Segoe UI` Consistency:** Set `Font.Name = "Segoe UI"` consistently (falls back gracefully on Arabic Windows with crisp shaping), keep explicit control heights (`TextBox >= 22 pt`, `Button >= 28 pt`), and avoid overlapping labels.
6. **MultiPage App Shell:** Use a `MultiPage` control with `Style = fmTabStyleNone` driven by your left (LTR) or right (RTL) flat sidebar buttons — instant SPA-like tab switching with zero flicker!

---

## 4. Production VBA Performance & Cross-Platform Patterns

| Anti-Pattern (Slow / Fragile) | Production Pattern | Typical Speedup / Benefit |
| :--- | :--- | :--- |
| Reading/writing cells in a `For` loop | Bulk read `arr = rng.Value2` -> process in memory -> bulk write `rng.Value2 = arr` | **50x–100x faster** |
| Leaving `ScreenUpdating`, `Calculation`, `EnableEvents` ON | Capture prior states into variables, disable in `BeginFastMode`, **always restore in `CleanExit:`** | **5x–20x faster**, zero frozen Excel |
| `ActiveSheet` / `.Select` / `.Activate` chains | Fully qualified `ws.ListObjects("tblSales").DataBodyRange` references | Zero focus flicker, fewer bugs |
| `CreateObject("Scripting.Dictionary")` unconditionally | Fails on **macOS** (`Error 429: ActiveX component can't create object` because `scrrun.dll` is Windows-only!) — use `#If Mac Then` with `Collection` or a pure-VBA Dictionary class | Cross-platform Win + Mac |
| Hardcoded column numbers (`Cells(r, 7)`) | `ListObject.ListColumns("Amount").Index` or header lookup dictionary | Survives column reordering |
| `On Error Resume Next` globally | Scoped `On Error GoTo ErrHandler` + structured `AuditLog` write + `CleanExit:` restore | Zero silent data corruption |
| Hardcoded `C:\Users\Name\...` paths | `ThisWorkbook.Path & Application.PathSeparator & "Exports"` (with OneDrive `https://` URL guard!) | Portable across PCs & cloud sync |
| Missing `Option Explicit` | Mandatory `Option Explicit` at top of **every** `.bas`, `.cls`, `.frm`, and sheet module | Catches typos at compile time |

*OneDrive / SharePoint Path Guard:* When a workbook is synced via AutoSave, `ThisWorkbook.Path` returns an `https://d.docs.live.net/...` URL instead of a local drive path! Detect `Left$(ThisWorkbook.Path, 4) = "http"` and redirect PDF exports to `Environ$("USERPROFILE") & "\Documents"` (Windows) or prompt via `Application.FileDialog(msoFileDialogFolderPicker)`.

---

## 5. Office Scripts (TypeScript) vs. VBA Decision Matrix

Per Microsoft Learn documentation, VBA serves **desktop-centric local automation**, while Office Scripts serve **cloud-first, cross-platform, Power Automate-connected automation**.

| Dimension | VBA Macros (`.xlsm` / `.xlsb`) | Office Scripts (`.osts` TypeScript) |
| :--- | :--- | :--- |
| **Language** | Visual Basic (VB6 heritage) | **TypeScript** (strictly typed JS superset) |
| **Excel for the Web** | **No** (stores file, cannot run/edit macros) | **Yes** (native run & record) |
| **Windows / Mac Desktop** | Yes (Windows full; Mac subset) | Yes (M365 commercial/edu) |
| **iOS / Android Mobile** | No | No |
| **Workbook / Cell Events** | **Yes** (`Workbook_Open`, `Worksheet_Change`, `BeforeClose`) | **No** (manual button or Power Automate trigger only) |
| **UserForms / Custom Dialogs** | **Yes** (full CRUD apps & login modals) | **No** (requires Office Web Add-in for custom task panes) |
| **Local File System / COM** | **Yes** (PDF export, Outlook, Word, PowerPoint bridge) | **No** (sandboxed; no local disk/registry/COM) |
| **Power Automate Cloud Flows** | **No** | **Yes** (scheduled, email, SharePoint, Teams triggers) |
| **External HTTP APIs** | WinHTTP / MSXML2 (Windows only) | Sandboxed `fetch` (strict admin/auth rules) |
| **Code Storage & Governance** | Embedded inside workbook (`.xlsm` / `.xlsb`) | Standalone `.osts` in OneDrive / SharePoint (centralized sharing) |
| **License Requirement** | Built into desktop Excel | Commercial M365 Business / Enterprise / Education |
| **Best Use Case** | Offline POS/Inventory/Company Shell, UserForms, Events, PPT/Word automation | Cloud reporting pipelines, Teams/Email digests, Excel-for-Web formatting |

*Hybrid Architecture Rule:* Many mature companies run **both**: Power Query for ETL, Office Scripts + Power Automate for nightly cloud table hygiene & email alerts, and VBA (or an ERP like Odoo/Zoho) only where desktop UserForms, events, or local PDF printing are essential.

---

## 6. Arabic RTL & Unicode-Safe VBA Engineering

VBA's legacy **Visual Basic Editor (VBE)** runs on Windows ANSI code pages (e.g., `CP-1256` on Arabic Windows, `CP-1252` on Western Windows). Pasting raw Arabic text directly into `.bas` modules turns into `????` mojibake the moment a colleague on an English/European PC opens the workbook!

### 6.1 Three Mandatory Rules for Multilingual VBA

1. **Keep `.bas` Source Code 100% Pure ASCII:**
   - Never hardcode Arabic, CJK, Cyrillic, Greek, or Hebrew literals inside `.bas` files.
   - Option A (Best for Company Apps): Store all UI labels, error messages, and button captions inside a `xlSheetVeryHidden` **`Strings`** localization table (`Key | en | ar | fr | ...`) and read them via `Application.Index` / `Collection`! Zero code edits to add a new language.
   - Option B (Short fixed literals): Build strings at runtime with **`ChrW(&HXXXX)`** UTF-16 code points! Example: `ChrW(&H0645) & ChrW(&H062A) & ChrW(&H0648) & ChrW(&H0641) & ChrW(&H0631)` produces `"متوفر"` ("In Stock") safely on *every* OS locale worldwide.
2. **UTF-8 File I/O (Never Legacy `Open ... For Output`):**
   - Native VBA `Open path For Output` writes ANSI bytes and corrupts Arabic/CJK CSV exports for Odoo/Zoho/ERP.
   - Use **`ADODB.Stream`** (Windows late-bound) with `Charset = "utf-8"` (remember UTF-8 **with BOM** if desktop Excel double-click opening is needed, or **without BOM** by stripping the first 3 bytes when feeding strict ERP importers!).
3. **Flip Both Sheet Direction & Alignments:**
   - `Worksheet.DisplayRightToLeft = True` mirrors column `A` to the **right** edge and flips grid direction.
   - `Window.DisplayRightToLeft = True` mirrors the active view orientation.
   - Remember: changing Excel's **Office Display Language** does **NOT** automatically change `Default direction` (`File > Options > Advanced > Display > Default direction`) — both must be set explicitly (crucial for KAU `STAT 110` MegaStat LTR fixes too!).
   - On UserForms, set `TextAlign = fmTextAlignRight` and `ReadingOrder = fmReadingOrderRightToLeft` on Arabic `Label`/`TextBox` controls, and mirror `Left` coordinates: `ctrl.Left = containerWidth - ctrl.Left - ctrl.Width`.

```vb
' Portable pure-ASCII helper to flip a worksheet between LTR and RTL
Public Sub SetSheetDirection(ByVal ws As Worksheet, ByVal isRTL As Boolean)
    ws.DisplayRightToLeft = isRTL
    ws.Cells.ReadingOrder = IIf(isRTL, xlRTL, xlLTR)
End Sub
```

*Cross-Reference:* All four production `.bas` modules (`modErrorAndSpeed.bas`, `modCompanyUI.bas`, `modCRUDAndSearch.bas`, `modExportPDF.bas`) live in `templates/vba_modules/` and follow every rule above. PowerPoint companion automation & micro-interactions are documented under `powerpoint-agent-skills` Skill #27 (`ppt-vba-macros-and-micro-interactions`).
