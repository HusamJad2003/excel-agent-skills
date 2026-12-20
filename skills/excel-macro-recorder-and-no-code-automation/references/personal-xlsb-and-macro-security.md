# PERSONAL.XLSB, `.xlsm` Save Guards & Macro Security Hygiene

Complete operational guide for storing reusable personal macros in **`PERSONAL.XLSB`**, preventing silent `.xlsx` macro loss, and resolving Windows **Mark-of-the-Web (MOTW)** macro blocks safely using **Trusted Locations** — **never** dangerous "Enable all macros" settings.

---

## 1. `.xlsx` vs `.xlsm` vs `.xlsb` vs `.xlam` Format Matrix

| Extension | Supports VBA Macros? | Binary / XML | File Size & Speed | Best Use Case |
| :--- | :--- | :--- | :--- | :--- |
| **`.xlsx`** | **NO** (strips all VBA!) | OOXML ZIP | Standard | Clean reports, client exports, formula-only templates, zero-macro sharing. |
| **`.xlsm`** | **YES** | OOXML ZIP + `vbaProject.bin` | Standard | Company apps, transfer forms, buttons, dashboards with VBA, Git-inspectable XML shell. |
| **`.xlsb`** | **YES** | Binary BIFF12 | **30–60% smaller, 2x faster open/save** | Huge `50+ MB` macro workbooks & `PERSONAL.XLSB`. *(Note: some cloud parsers/Power Automate ignore `.xlsb`!)* |
| **`.xlam`** | **YES** (Add-in, no visible sheets) | OOXML Add-in | Tiny | Ribbon utilities & reusable tools shared across every workbook (like `MegaStat.xlam`). |

### Mandatory `.xlsm` Save Guard Discipline
Preserved from *اسرار الاكسل طريقة عمل ازرار التنقل بين اوراق العمل فى الاكسل* (Excel With Me — ممدوح صلاح الدين, `IDEA-0129`).
1. Go to **`File > Save As`** (`F12`).
2. Change **`Save as type`** from `Excel Workbook (*.xlsx)` to **`Excel Macro-Enabled Workbook (*.xlsm)`**.
3. Click **`Save`** and verify the window title bar ends in **`.xlsm`**.
4. **If Excel shows the warning:** *"The following features cannot be saved in macro-free workbooks: VB project"* -> **ALWAYS click `No`**, then switch `Save as type` to **`.xlsm`**! Clicking **`Yes`** permanently deletes every module, UserForm, and button link inside that saved copy.

> **No-VBA Alternative Check:** If a workbook only needs **sheet-to-sheet sidebar navigation** with zero dynamic logic, prefer **Hyperlinks (`Ctrl + K > Place in This Document`)** and deliver a clean **`.xlsx`** file that opens with zero security warnings!

---

## 2. Setting Up `PERSONAL.XLSB` (Your Universal Utility Toolbox)

`PERSONAL.XLSB` opens automatically in a hidden window every time Excel launches, making your utility macros available inside **every** workbook — including raw `.csv` and `.xlsx` exports downloaded from ERP/accounting tools.

### First-Time Creation (30 Seconds)
1. Open any blank workbook.
2. Go to **`Developer > Record Macro`**.
3. Name it `InitPersonalWorkbook` -> set **`Store macro in: Personal Macro Workbook`** -> click `OK`.
4. Click cell `A1`, then click **`Stop Recording`**.
5. Close Excel -> when prompted ***"Do you want to save the changes you made to the Personal Macro Workbook?"***, click **`Save`**.
   - **Windows file path:** `%APPDATA%\Microsoft\Excel\XLSTART\PERSONAL.XLSB`
   - **Mac file path:** `~/Library/Group Containers/UBF8T346G9.Office/User Content/Startup/Excel/PERSONAL.XLSB`

### Managing & Backing Up `PERSONAL.XLSB`
- **Edit hidden macros:** `Alt + F11` -> expand `VBAProject (PERSONAL.XLSB)` in Project Explorer -> delete the dummy `InitPersonalWorkbook` sub and paste your personal helpers (or import `modErrorAndSpeed.bas`!).
- **Quick-Access Toolbar (QAT) one-click launch:**
  `File > Options > Quick Access Toolbar` -> `Choose commands from: Macros` -> select `PERSONAL.XLSB!YourMacro` -> **`Add >>`** -> click **`Modify...`** to pick a clean icon!
- **Unhide to inspect sheets (rarely needed):** `View > Window > Unhide > PERSONAL` (re-hide via `View > Hide` before exiting so it stays invisible).
- **Backup rule:** Copy `PERSONAL.XLSB` monthly to OneDrive/cloud backup AND export individual `.bas` modules (`Right-click module > Export File...`) into Git!

### Critical `PERSONAL.XLSB` Trap
- Inside `PERSONAL.XLSB`, **`ThisWorkbook`** points to `PERSONAL.XLSB` itself — **NEVER** the user's open report!
- Always target **`ActiveWorkbook`** / **`ActiveSheet`** (with `If ActiveWorkbook Is Nothing Then Exit Sub` guard) for personal utilities.
- Conversely, inside deliverable `.xlsm` apps, always target **`ThisWorkbook`** so clicking another open workbook cannot corrupt the wrong file!

---

## 3. Macro Security Hygiene (Mark-of-the-Web & Trusted Locations)

Since Microsoft 365 disabled internet macros by default (2022+ security policy), downloaded or emailed `.xlsm` files show a **red/pink Security Risk bar**:
> *"SECURITY RISK — Microsoft has blocked macros from running because the source of this file is untrusted."*

### Safe Resolution Path (Ordered Best -> Acceptable)
1. **Option 1 — Code-Sign with an Enterprise Certificate (IT / Teams):** Sign the VBA project (`Alt + F11 > Tools > Digital Signature`) with an internal PKI or commercial certificate. Zero warnings for signed releases.
2. **Option 2 — Windows File Properties `Unblock` (Single Verified File):**
   - **Close Excel completely first.**
   - In Windows File Explorer, right-click the **verified trusted `.xlsm`** file -> **`Properties`**.
   - Under **`General` > `Security`**, check **`Unblock`** -> click **`Apply` > `OK`**.
   - *PowerShell equivalent (single verified file):*
     ```powershell
     Unblock-File -Path "C:\TrustedWork\CompanyApp.xlsm"
     ```
   - *(Always verify sender identity and inspect VBA source with `Alt + F11` before unblocking external files!)*
3. **Option 3 — Dedicated `Trusted Location` Folder (Ongoing Internal Apps):**
   - Create a dedicated local folder, e.g., `C:\ExcelTrustedApps\` — **NEVER** add `Downloads`, `Desktop`, `Temp`, or the entire `C:\` drive!
   - In Excel: **`File > Options > Trust Center > Trust Center Settings... > Trusted Locations > Add new location...`** -> browse to `C:\ExcelTrustedApps\` -> check *Subfolders* only if strictly controlled.
   - Move **only audited company `.xlsm`/`.xlam` files** into that folder.

### Trust Center Setting Standard
| Setting (`Trust Center > Macro Settings`) | Verdict | Why |
| :--- | :--- | :--- |
| **`Disable VBA macros with notification`** | **RECOMMENDED** | Prompts safely on unknown files; lets verified Trusted Locations & signed files run smoothly. |
| `Disable VBA macros without notification` | Enterprise lockdown | Safe default when using Office Scripts or IT-only signed add-ins. |
| **`Enable VBA macros (not recommended)`** | **NEVER USE** | Executes hostile macros from phishing attachments automatically with zero warning! |
| `Trust access to the VBA project object model` | **Keep OFF** | Leave unchecked unless a specific trusted code-generation tool requires it temporarily. |

### Pre-Flight Inspection Checklist for Untrusted `.xlsm` Files
Before clicking **Enable Content** or **Unblock** on an `.xlsm` received externally:
1. Open Excel in **Safe / Disabled Mode** (hold `Shift` while opening the file, preventing `Workbook_Open` / `Auto_Open`!).
2. Press `Alt + F11` and check **`ThisWorkbook`** (`Workbook_Open`), **`Auto_Open`**, and every module for suspicious calls: `Shell`, `WScript.Shell`, `PowerShell`, `MSXML2.XMLHTTP`, `URLDownloadToFile`, `Kill`, or obfuscated `Chr(...)` chains.
3. Only after confirming clean code should you unblock or move to a Trusted Location.

---

## 4. Distributing No-Code / Macro Workbooks Across Teams
- Include a crisp **`StartHere` / `README` tab** listing: required Excel version (`Windows M365` / `Mac`), `Unblock` steps, **shortcut to exit Kiosk mode**, and sheet protection contact.
- Keep **zero `PERSONAL.XLSB` dependencies** inside shared `.xlsm` files.
- Provide a **read-only `.xlsx` viewer export** (via `modExportPDF.bas` or Save As Values) for executives opening files on **iOS / Android / Excel for the Web** where VBA does not execute.

---

## 5. Real Catalog Video References
- **Saving Navigation Buttons as `.xlsm`:** *اسرار الاكسل طريقة عمل ازرار التنقل بين اوراق العمل فى الاكسل* — Excel With Me (ممدوح صلاح الدين) (`11.1 min`, `44,515 views`): https://www.youtube.com/watch?v=fC11NQ1L6RQ
- **Switch VBA vs Office Scripts Context:** *Do You Need to SWITCH from Excel VBA Macros to Office Scripts?* — Leila Gharani (`13.0 min`): https://www.youtube.com/watch?v=DOvHqukAGTY
- **Side Menu (Zero-VBA `.xlsx` Alternative):** *Design a Professional Excel Dashboard Side Menu (No VBA)* — Other Level's (`4.5 min`): https://www.youtube.com/watch?v=Q3jgA61OlcA
