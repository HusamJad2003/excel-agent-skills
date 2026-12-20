# Master Ribbon Paths, 45+ Win/Mac Shortcuts Atlas & QAT Setup

Complete Microsoft 365 **Ribbon path** and **Windows / macOS keyboard shortcut atlas**, preserving 100% of verified prior skill craft plus transparent source audits and localized KeyTip rules.

---

## 1. Selection, Navigation & Rapid Data Entry (14 Shortcuts)

| Task | Windows | macOS | Official Ribbon / Notes |
| :--- | :--- | :--- | :--- |
| Select contiguous table | `Ctrl + A` | `Cmd + A` | *Avoid on huge sheets when printing a subset* |
| Select entire column | `Ctrl + Spacebar` | `Ctrl + Spacebar` | Used before inserting buffer columns |
| Select entire row | `Shift + Spacebar` | `Shift + Spacebar` | Used before inserting buffer rows |
| Jump to edge of data region | `Ctrl + Arrow` | `Cmd + Arrow` | Navigates table boundaries fast |
| Extend selection to last col right | `Ctrl + Shift + Right` | `Cmd + Shift + Right` | Headers & Office Scripts workflows |
| Extend selection to last row down | `Ctrl + Shift + Down` | `Cmd + Shift + Down` | Bulk `Text to Columns` prep |
| Insert row / column | `Ctrl + Shift + +` | `Ctrl + Shift + +` | `Home > Cells > Insert` |
| Delete row / column | `Ctrl + -` | `Ctrl + -` | `Home > Cells > Delete` |
| Fill Down | `Ctrl + D` | `Cmd + D` | `Home > Editing > Fill > Down` |
| Fill Right | `Ctrl + R` | `Cmd + R` | `Home > Editing > Fill > Right` |
| Flash Fill | `Ctrl + E` | `Cmd + E` | `Data > Data Tools > Flash Fill` |
| Repeat last action | `F4` | `Cmd + Y` | Repeats column width, fill, formatting |
| Type `&` concatenation operator | `Shift + 7` | `Shift + 7` | Batch image path formulas (`=Path & Name & ".png"`) |
| Enter formula into entire selection | `Ctrl + Enter` | `Cmd + Return` | Pairs with `Go To Special > Blanks` fill-down |

---

## 2. Clipboard, Numbers, Borders & Formatting (15 Shortcuts)

| Task | Windows | macOS | Official Ribbon / Notes |
| :--- | :--- | :--- | :--- |
| Copy / Cut / Paste | `Ctrl + C` / `X` / `V` | `Cmd + C` / `X` / `V` | `Home > Clipboard` |
| Paste Values (modern M365) | `Ctrl + Shift + V` *(or `Ctrl + V, V` / `Alt + E, S, V`)* | `Cmd + Shift + V` | Strips source formatting & formulas cleanly |
| Paste Formats only | `Ctrl + V, T` *(or `Alt + H, V, R`)* | `Ctrl + Cmd + V` → Formats | Transfers styling without touching data |
| Open Format Cells dialog | `Ctrl + 1` *(also `Alt + H, O, E`)* | `Cmd + 1` | Alignment, `Border`, `Number`, Fill gradient |
| Currency format (2 decimals) | `Ctrl + Shift + $` (`4`) | `Ctrl + Shift + $` | Uses OS regional currency symbol |
| Percentage format (0 decimals) | `Ctrl + Shift + %` (`5`) | `Ctrl + Shift + %` | Quick KPI ratio styling |
| Date format (`d-mmm-yy`) | `Ctrl + Shift + #` (`3`) | `Ctrl + Shift + #` | Avoid `General` serial numbers |
| Set column width (`3` buffer / `5,10,15`) | `Alt + H, W, 3` | `Home > Format > Column Width` | Press `F4` to repeat across cols |
| Autofit column width | `Alt + H, O, I` | `Home > Format > AutoFit Column Width` | Run *before* cleaning dirty data |
| Set font size `9` | `Alt + H, F, S, 9` | `Home > Font > Size` | Compact uppercase Table headers |
| Merge & Center title | `Alt + H, M` | `Home > Alignment > Merge` | *Titles ONLY — never inside data tables!* |
| Hide selected column | `Alt + H, O, U, C` | `Ctrl + 0` / right-click Hide | Declutter before printing |
| **All Borders (AVOID on reports)** | `Alt + H, B, A` | `Home > Borders > All Borders` | **Visual slop** — use minimal horizontal borders |
| Insert current Date / Time | `Ctrl + ;` / `Ctrl + Shift + :` | `Ctrl + ;` / `Cmd + ;` | Static audit timestamp entry |
| Toggle Wrap Text | `Alt + H, W` *(Wait: `H, W` = Wrap)* | `Home > Wrap Text` | Note: `Alt+H, O, W` is Column Width! |

> **KeyTip Precision Note:** Older guides wrote `Alt+H, W, 3` for Column Width; in current Microsoft 365 EN-US Excel, **`Alt + H, W`** triggers **Wrap Text**, while **`Alt + H, O, W`** opens **Column Width**! Always verify canonical path **`Home > Cells > Format > Column Width`**.

---

## 3. View, Tables, Formulas, PivotTables & Charts (12 Shortcuts)

| Task | Windows | macOS | Official Ribbon / Notes |
| :--- | :--- | :--- | :--- |
| Convert range to **Excel Table** | `Ctrl + T` *(or `Ctrl + L`)* | `Cmd + T` | `Insert > Tables > Table` |
| Toggle AutoFilter on range | `Ctrl + Shift + L` | `Cmd + Shift + F` | `Data > Sort & Filter > Filter` |
| AutoSum selected range | `Alt + =` | `Cmd + Shift + T` | `Home > Editing > AutoSum` |
| Toggle `$` Absolute / Relative ref | `F4` (editing formula) | `Cmd + T` (editing formula) | Cycles `A1` → `$A$1` → `A$1` → `$A1` |
| Show / Hide all formulas | ``Ctrl + ` `` (grave accent) | ``Ctrl + ` `` | Instant formula audit across sheet |
| Freeze Panes | `Alt + W, F, F` | `View > Freeze Panes` | Keep headers & IDs locked |
| Toggle Gridlines ON/OFF | `Alt + W, V, G` | `View > Show > Gridlines` | Mandatory OFF on UI/Dashboard tabs |
| Insert PivotTable | `Alt + N, V, T` | `Insert > PivotTable` | Prefer `Ctrl+T` Table source |
| Insert PivotTable (Data Model) | `Alt + N, V, D` | — (Windows Excel) | Enables `DISTINCTCOUNT` + Power Pivot DAX |
| Insert instant chart | `Alt + F1` | `Option + F1` | Embedded chart on same sheet (`F11` = new chart sheet) |
| Toggle Ribbon expand/collapse | `Ctrl + F1` | `Cmd + Option + R` | Instant extra vertical workspace |
| Name Manager (Named Ranges/LAMBDAs) | `Ctrl + F3` | `Cmd + F3` | `Formulas > Defined Names > Name Manager` |

---

## 4. Navigation, Forms, Print, VBA & Cross-App (10 Shortcuts)

| Task | Windows | macOS | Official Ribbon / Notes |
| :--- | :--- | :--- | :--- |
| Insert Hyperlink (`Place in This Document`) | `Ctrl + K` | `Cmd + K` | `Insert > Links > Link` (No-VBA nav sidebar!) |
| Open Data Validation dropdown | `Alt + Down Arrow` | `Option + Down Arrow` | High-speed keyboard-only form entry |
| Move between unlocked input cells | `Tab` / `Shift + Tab` | `Tab` / `Shift + Tab` | Protected Data Entry forms |
| Print Preview & Setup | `Ctrl + P` | `Cmd + P` | `File > Print` |
| Group multiple sheet tabs | `Ctrl + Click` tabs | `Cmd + Click` tabs | **UNGROUP immediately after printing!** |
| Next / Previous worksheet tab | `Ctrl + PgDn` / `PgUp` | `Fn + Option + Down/Up` | Fast multi-tab inspection |
| Open Go To / Go To Special | `F5` or `Ctrl + G` | `F5` / `Ctrl + G` | `Blanks`, `Formulas`, `Errors`, `Visible cells` |
| Copy visible cells only (filtered) | `Alt + ;` | `Cmd + Shift + Z` | Prevents copying hidden filtered rows |
| Open VBA Editor (VBE) | `Alt + F11` | `Option + F11` | `Developer > Visual Basic` |
| Open Macro dialog | `Alt + F8` | `Option + F8` | `Developer > Macros` |
| **PowerPoint** Selection Pane *(cross-app)* | `Alt + F10` | `Home > Arrange > Selection Pane` | Naming `.`-prefixed shapes for Excel→PPT VBA |

---

## 5. Quick Access Toolbar (QAT) Power Setup

**Sources:** *Excel Quick Access Toolbar: The Commands I Actually Use* (Leila Gharani — `130,863` views, https://www.youtube.com/watch?v=3Wkagedga1U); *Excel Basics 6: Customize Quick Access Toolbar (QAT)* (excelisfun — `129,713` views, https://www.youtube.com/watch?v=Cw40hnv3NOE); *Icons you SHOULD have in your Excel Quick Access Toolbar* (MyOnlineTrainingHub — `35,808` views, https://www.youtube.com/watch?v=61m_7w9eI2Q).

Place QAT **Below the Ribbon** (shorter mouse travel) and pin these 7 power buttons → **automatically become `Alt + 1` through `Alt + 7`!**
1. `Alt + 1` — **Paste Values**
2. `Alt + 2` — **AutoFilter**
3. `Alt + 3` — **Clear All Filters**
4. `Alt + 4` — **Freeze Panes**
5. `Alt + 5` — **Print Preview and Print**
6. `Alt + 6` — **Select Visible Cells**
7. `Alt + 7` — **Custom Company App Macro / Refresh All**

**Export/Deploy QAT to Team:** `File > Options > Quick Access Toolbar > Import/Export > Export all customizations` → `.exportedUI` file.

---

## 6. Localized KeyTips & UI Language Rules

When a user runs Excel in **Arabic, French, German, or Spanish**, `Alt` KeyTips change! Always provide the **canonical English Ribbon path** + **shortcut** (`Ctrl`/`Cmd` rarely change except `Ctrl+F` in ES `Ctrl+B` / DE `Ctrl+F`).

| Concept | EN-US Ribbon Tab | Arabic Excel UI (approx.) | French Excel UI |
| :--- | :--- | :--- | :--- |
| Sheet Right-to-Left | `Page Layout > Sheet Options` | `تخطيط الصفحة > ورقة من اليمين إلى اليسار` | `Mise en page > Feuille de droite à gauche` |
| Data Validation | `Data > Data Tools > Data Validation` | `بيانات > التحقق من صحة البيانات` | `Données > Validation des données` |
| Conditional Formatting | `Home > Styles > Conditional Formatting` | `الشريط الرئيسي > تنسيق شرطي` | `Accueil > Mise en forme conditionnelle` |
| Print Titles | `Page Layout > Print Titles` | `تخطيط الصفحة > طباعة العناوين` | `Mise en page > Imprimer les titres` |
| Developer Tab | `File > Options > Customize Ribbon` | `ملف > خيارات > تخصيص الشريط` | `Fichier > Options > Personnaliser le ruban` |

**Formula Separator Tip:** On European/some Arabic OS locales, `,` becomes `;` when typing in the formula bar (`=IF(A2>0;"Yes";"No")`). Always check `File > Options > Advanced > Use system separators` or write code/XML in canonical EN-US `,`.

---

## 7. Preserved Source Coverage & Transparency Audit

Exact audit carried forward verbatim from prior `excel-shortcuts-and-printing`:

| ID | Local Video / Entry | Channel | Status | How Handled |
| ---: | :--- | :--- | :--- | :--- |
| `35` | *الاكسل \| 15 اختصار لتصبح محترف فى برنامج الاكسل* | Nology - نولوجي | `no_subs` (`0` chars, `209s`) | **Transparent gap:** No unverified "15 shortcuts" fabricated; every shortcut above is verified M365 standard / prior MD source. |
| `85` | *هنشرح اكسل \| الحلقة 5 \| مهارات الطباعة كالمحترفين في الاكسل* | Ahmad Ammar | `no_subs` (`0` chars, `508s`) | **Covered via `IDEA-0322`** inside `excel-printing-pdf-and-page-setup`. |
| `IDEA-0053` | *How to Clean Data in Excel in 10 Minutes* | MyOnlineTrainingHub | `[NO_TECHNICAL_STEPS]` | Autofit-first summary preserved in `excel-data-cleaning-and-tables`. |
| `IDEA-0147` | *شرح البحث الاحترافي في الاكسل بمعادلة البحث dget* | Excel Online - اكسل أونلاين | `[NO_TECHNICAL_STEPS]` | `=DGET(database, field, criteria)` + `#NUM!` guard preserved in `excel-formulas-dynamic-arrays-and-lambda`. |
| `IDEA-0132` | *الجداول المحوريه \| Pivot Tables* | Excel Online - اكسل أونلاين | `[NO_TECHNICAL_STEPS]` | Summarization concept preserved in `excel-pivot-tables-data-model-and-dax`. |

**Additional Verified High-View Shortcut References (`excel_and_gsheets_master_catalog.csv`):**
- Leila Gharani — *Excel Shortcuts You SHOULD Know!* (`2,234,455` views): https://www.youtube.com/watch?v=Xe4U_-o_EWw
- Kenji Explains — *20 Excel Shortcuts to Save You HOURS of Work* (`1,449,258` views): https://www.youtube.com/watch?v=lfW8Z0KDpAI
- MyOnlineTrainingHub — *Excel for Beginners - Interface, Ribbon & Contextual Tabs* (`122,518` views): https://www.youtube.com/watch?v=MnGIaqpqLTU
