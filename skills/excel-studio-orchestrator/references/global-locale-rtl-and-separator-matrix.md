# Global Locale, Script, RTL & Formula Separator Matrix

Technical reference for executing all **21 Excel Agent Skills** reliably across English, Arabic, European, CJK, Indic, and bilingual workbooks on Windows, macOS, Excel for Web, Mobile, and Google Sheets.

---

## 1. Script Family, Fonts & Sheet Direction Matrix

| Script Group | BCP-47 Examples | Sheet Direction (`rightToLeft`) | Recommended Windows / Cross-Platform Fonts | Column Width Buffer | Notes |
| :--- | :--- | :---: | :--- | :---: | :--- |
| **Latin (EN/ES/FR/DE/PT/IT/TR)** | `en-US`, `en-GB`, `fr-FR`, `de-DE` | `False` (LTR) | `Segoe UI` / `Aptos` / `Arial` / `Calibri` | `+2–3` chars | Check `,` vs `;` list separator on EU locales |
| **Cyrillic & Greek** | `ru-RU`, `uk-UA`, `el-GR` | `False` (LTR) | `Segoe UI` / `Arial` / `Noto Sans` | `+2–3` chars | Decimal comma common in `ru-RU`/`uk-UA` |
| **Arabic / Persian / Urdu (RTL)** | `ar-SA`, `ar-EG`, `ar-AE`, `fa-IR`, `ur-PK` | **`True` (RTL)** | `Segoe UI` / `Arial` / `Tahoma` / `Cairo` | `+4–5` chars | Set `ReadingOrder = xlRTL` on cells & `rightToLeft = True` on sheet |
| **Hebrew (RTL)** | `he-IL` | **`True` (RTL)** | `Segoe UI` / `Arial` / `Noto Sans Hebrew` | `+3–4` chars | Isolate LTR SKU/code cells explicitly |
| **Simplified Chinese** | `zh-CN`, `zh-SG` | `False` (LTR) | `Microsoft YaHei` / `Noto Sans SC` | `+3` chars (double-width) | Bump row height `+25%` (`18–22 pt` min) |
| **Traditional Chinese** | `zh-TW`, `zh-HK` | `False` (LTR) | `Microsoft JhengHei` / `Noto Sans TC` | `+3` chars (double-width) | Check Big5 legacy CSVs → convert to UTF-8 BOM |
| **Japanese** | `ja-JP` | `False` (LTR) | `Yu Gothic` / `Meiryo` / `Noto Sans JP` | `+3` chars (double-width) | Watch Shift-JIS CSV import encoding |
| **Korean** | `ko-KR` | `False` (LTR) | `Malgun Gothic` / `Noto Sans KR` | `+3` chars | Bump row height `18–22 pt` |
| **Indic Abugidas (HI/BN/TA/TE)** | `hi-IN`, `bn-BD`, `ta-IN` | `False` (LTR) | `Nirmala UI` / `Noto Sans Devanagari` | `+4` chars | Extra row height (`+30%`) for vowel signs |
| **Thai / SE Asian** | `th-TH`, `vi-VN`, `lo-LA` | `False` (LTR) | `Leelawadee UI` / `Noto Sans Thai` | `+4` chars | Extra top/bottom padding for tone marks |

> **Excel `###` Safety Rule:** Fonts render slightly wider in Excel PDF export and LibreOffice/Linux than in Windows screen GDI. Always add **`+2–5` character units** on calculated width (or `+18%` padding for numeric/currency columns) so numbers never collapse into `###`.

---

## 2. Regional Formula Separator, Decimal & Paper Size Matrix

| Region / Locale | Decimal | Thousands | Formula Arg Separator | Typical Paper | Date Default | Example `IF` Formula |
| :--- | :---: | :---: | :---: | :---: | :---: | :--- |
| **US / UK / CA (`en-US`, `en-GB`)** | `.` | `,` | **`,`** | `Letter` (US/CA) / `A4` (UK) | `MM/DD/YYYY` (US) / `DD/MM/YYYY` (UK) | `=IF(A2<=20,"Reorder","OK")` |
| **Arab Gulf / Egypt / Levant (`ar-*`)** | `.` or `٫` | `,` or `٬` | **`,` or `;`** *(depends on OS Regional Settings!)* | **`A4`** | `DD/MM/YYYY` | `=IF(A2<=20,"Reorder","OK")` / `;` on EU/AR-FR OS |
| **France / Germany / Spain / Italy / Brazil** | `,` | `.` or ` ` | **`;`** | **`A4`** | `DD/MM/YYYY` or `DD.MM.YYYY` | `=IF(A2<=20;"Reorder";"OK")` |
| **MENA / North Africa (`fr-MA`, `fr-TN`)** | `,` | ` ` | **`;`** | **`A4`** | `DD/MM/YYYY` | `=IF(A2<=20;"Reorder";"OK")` |
| **Japan / China / Korea** | `.` | `,` | **`,`** | **`A4`** | `YYYY/MM/DD` | `=IF(A2<=20,"Reorder","OK")` |
| **OOXML / `openpyxl` / VBA `.Formula`** | **ALWAYS `.`** | *(none)* | **ALWAYS `,`** | Explicit code (`9` = A4, `1` = Letter) | Serial / ISO `YYYY-MM-DD` | Excel auto-translates `.Formula` to user's UI language! |

> **Golden Rule for Code Authors:** In `.xlsx` XML (`openpyxl`, `xlsxwriter`), Office Scripts (`TypeScript`), and VBA `.Formula` / `.Formula2`, **ALWAYS write canonical US-English function names with comma `,` argument separators and dot `.` decimals**. Excel translates them automatically when opened on a German, French, or Arabic machine. Only use `.FormulaLocal` if parsing raw user-typed local strings (almost never recommended).

---

## 3. Native Arabic & RTL Sheet Mechanics

### 3.1 Desktop Excel Ribbon Path
- **Single Sheet:** `Page Layout > Sheet Options > Sheet Right-to-Left` (moves Column `A` to the **right** edge and flips the horizontal scrollbar).
- **Default for New Sheets:** `File > Options > Advanced > Display > Default direction > Right-to-left`.
- **Text Direction inside Cells:** `Home > Alignment > Text Direction > Right-to-Left` (separate from sheet direction — needed for mixed Arabic + English SKUs!).

### 3.2 `openpyxl` Native RTL Snippet
```python
ws.sheet_view.rightToLeft = True
from openpyxl.styles import Alignment
ws["A1"].alignment = Alignment(
    horizontal="right",
    vertical="center",
    readingOrder=2,  # 0=Context, 1=LTR, 2=RTL
    wrap_text=True,
)
```

### 3.3 VBA Native RTL Snippet (ASCII-Safe!)
```vba
Public Sub ApplySheetRTL(ByVal ws As Worksheet, ByVal enableRTL As Boolean)
    ws.DisplayRightToLeft = enableRTL
End Sub
```

### 3.4 Unicode-Safe Arabic Strings in VBA (Zero `????` Mojibake!)
Standard VBA `.bas` files saved on non-Arabic Windows codepages (`CP1252`) corrupt raw Arabic characters into `????`! **Two sanctioned patterns:**
1. **Cell Lookup Table (BEST — Recommended):** Keep all localized labels (`EN` / `AR` / `FR`) inside a hidden `tbl_i18n` Excel Table on `sys_Config` (UTF-8 native inside `.xlsx`/`.xlsm` XML!). VBA simply reads `lbl = GetText("MSG_SAVED", langCode)`.
2. **`ChrW(&H...)` Helper:** For short hardcoded fallback strings inside `.bas` modules, emit Unicode codepoints via `ChrW()`:
   ```vba
   ' Returns Arabic word for "Balanced" (متوازن) safely on ANY Windows locale
   Public Function ArBalanced() As String
       ArBalanced = ChrW(&H645) & ChrW(&H62A) & ChrW(&H648) & _
                    ChrW(&H627) & ChrW(&H632) & ChrW(&H646)
   End Function
   ```
- **Never** rely on `MsgBox` with hardcoded non-ASCII literals inside `.bas` files distributed globally; use `i18n` sheet lookup or Win32 `MessageBoxW` only when full Unicode title/body is mandatory.
- **CSV UTF-8 Rule:** When exporting Arabic/CJK CSVs for Excel or ERP (Odoo/Zoho), ALWAYS write **UTF-8 with BOM (`utf-8-sig`)** if opening directly in Windows Excel double-click; write **UTF-8 (no BOM)** when specifically required by strict Linux CLI loaders (check target ERP rule in `excel-erp-odoo-zoho-migration-and-bridge`).

---

## 4. BiDi Mixed-Text & LTR Isolation Rules

When placing English codes, formulas, emails, phone numbers, or SKUs inside an RTL Arabic worksheet:
1. Give ID/SKU/Phone/Code columns explicit **`readingOrder = 1` (LTR)** and **`horizontal = "left"`** (or `"center"`), even on an RTL sheet.
2. Wrap inline technical tokens with Unicode directional isolates when concatenating strings:
   - **LRI** (`\u2066`) … **PDI** (`\u2069`) for LTR spans inside Arabic sentences.
   - **RLI** (`\u2067`) … **PDI** (`\u2069`) for Arabic spans inside English sentences.
3. For **Excel Charts on RTL Sheets**, check `Format Axis > Axis Options > Categories in reverse order` for chronological time-series charts so months read right-to-left (`يناير` on the right → `ديسمبر` on the left), and position legend cleanly on the top or left/right away from the sidebar.
4. Keep **numerals consistent**: default to Western Arabic digits `0-9` for finance, accounting, barcodes, ERP imports, and BI dashboards (`$1,245.50`), because formulas, scanners, and ERP parsers require `0-9`. Only use display-only Hindi-Arabic digits (`٠-٩`) via custom number format `[$-2000000]0` when a printed government/editorial form explicitly mandates them (underlying cell value remains numeric `0-9`!).

---

## 5. Cross-Platform Mirroring Checklist (LTR ↔ RTL Company UI)

| UI Element | LTR Position (`rightToLeft = False`) | RTL Mirrored Position (`rightToLeft = True`) |
| :--- | :--- | :--- |
| **Navigation Sidebar** | Columns `A:B` (left edge) | Columns `A:B` (automatically renders on **right** edge!) |
| **Brand Logo & App Title** | Top of sidebar / Top-left header | Top of sidebar / Top-right header |
| **KPI Card Delta Arrow** | Right or beside metric | Opposite mirrored edge (keep `▲/▼` + `+12.4%` LTR isolated!) |
| **Data Entry Labels vs Inputs** | Label left, Input right | Label right (`Col C`), Input left (`Col D`) |
| **Action Buttons (`Save`/`Reset`)** | Primary right (`Save`), Secondary left | Primary left (`Save`), Secondary right |
| **Sheet Navigation Tabs** | Hidden in App Shell (or left-to-right flow) | Right-to-left flow (`الرئيسية` first on the right) |
| **Print Alignment & Margins** | Mirror margins left/right if binding | Mirror header/footer (`&R` page title, `&L` page number for RTL print) |
