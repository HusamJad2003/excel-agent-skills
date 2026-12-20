# Excel Tables (`Ctrl+T`), Structured Refs & Rapid Cleaning Pipeline

Complete hands-on runbook for structuring clean Excel Tables, eliminating formatting traps, running one-time cleaning workflows (`Flash Fill`, `Text to Columns`, `Remove Duplicates`, `Go To Special > Blanks`), and handling Mobile/iPad spreadsheets.

---

## 1. Pre-Cleaning Hygiene (`Autofit` First) & Official `Ctrl+T` Excel Tables

### 1.1 Mandatory First Steps
**Sources:** *Do's & Don'ts of Excel Spreadsheet Design* (Leila Gharani); *How to Clean Data in Excel in 10 Minutes* (MyOnlineTrainingHub — `IDEA-0053`, source summary).
1. **Duplicate the raw tab** (`Right-click tab > Move or Copy > Create a copy`) before modifying any client file so original records remain recoverable.
2. **Autofit rows & columns first:** Press `Ctrl + A` (select all) -> **`Alt + H, O, I`** (AutoFit Column Width) -> **`Alt + H, O, A`** (AutoFit Row Height). Never clean while columns are too narrow to expose hidden spaces, `###`, or truncation.
3. **Unmerge all cells** inside the data block: Select data -> `Home > Merge & Center > Unmerge Cells`.
4. **Confirm clean table shape:**
   - Row 1 holds unique, non-empty column headers.
   - Zero blank rows above Row 1 (and zero blank rows/columns inside the dataset).
   - Zero summary/subtotal rows mixed inside the raw transaction block.

### 1.2 Create & Name Official Excel Tables (`Ctrl+T`)
1. Click any single cell inside the clean range -> press **`Ctrl + T`** (check **`My table has headers`** -> `OK`).
2. Immediately rename the table via **`Table Design > Table Name`** (prefix with **`tbl`**, no spaces): e.g., `tblSales`, `tblInventory`, `tblEmployees`.
3. Enable **`Table Design > Total Row`** (`Ctrl + Shift + T`) only when not connecting the table as a raw feed to Power Query. *(Wait: Power Query automatically strips Total Rows only if filtered; better to keep raw source Tables without Total Rows.)*

### 1.3 Structured Reference Cheat Sheet (`tblSales`)
| Syntax | Resolves To |
| :--- | :--- |
| `tblSales[Amount]` | Data rows only in `Amount` column (auto-expands!) |
| `[@Amount]` | Same row's `Amount` value (calculated column formula) |
| `tblSales[[#Headers],[Amount]]` | Header cell `"Amount"` |
| `tblSales[#All]` | Headers + data + totals |
| `tblSales[#Data]` | All data rows without headers |
| `tblSales[#Totals]` | Total row only |
| `tblSales[[Region]:[Amount]]` | Contiguous range of columns |
| `tblSales[@[Qty]:[UnitPrice]]` | Row-level slice across columns |

- **Pro Tip:** Convert a Table back to a normal range via `Table Design > Convert to Range` if you ever need to spill dynamic array formulas inside the columns.

---

## 2. Rapid In-Sheet Cleaning Toolkit

### 2.1 `Go To Special > Blanks` Fill-Down (Fixing Exported Merged Headers)
When ERP/accounting exports leave blank cells beneath category labels after unmerging:
1. Select the entire column(s) with gaps (e.g., `A2:B500`).
2. Press **`Ctrl + G`** (or **`F5`**) -> **`Special...`** -> **`Blanks`** -> **`OK`**. *(Every blank cell is now selected; note the active cell, e.g., `A3`.)*
3. Type **`=`** then press **`Up Arrow`** (`=A2`).
4. Press **`Ctrl + Enter`** *(NOT plain `Enter`!)* to fill every blank cell simultaneously with the cell directly above it.
5. **Mandatory Freeze:** Select `A2:B500` -> `Ctrl + C` -> **`Paste Values`** (`Ctrl + Alt + V, V` or `Alt + H, V, V`) so sorting later never scrambles links!

### 2.2 `Flash Fill` (`Ctrl+E`) — Pattern Extraction & Reformatting
1. Type **1–2 exact examples** in a blank adjacent column next to your raw column (e.g., from `"ali.hassan@company.com"` type `"Ali Hassan"`).
2. Press **`Ctrl + E`** (or `Data > Flash Fill`).
3. **Spot-Check Guard:** Always audit the **first, middle, and last 10 rows** + rows with 3-part names or hyphens — `Flash Fill` creates **static values** (not live formulas!) and can guess edge cases wrongly. For permanent repeatable logic, use `TEXTBEFORE`/`TEXTAFTER`/`TEXTSPLIT` instead.

### 2.3 `Data > Text to Columns` (Safe Non-Destructive Splitting)
**Source:** *Master Data Cleaning Essentials on Excel in Just 10 Minutes* (Kenji Explains — `IDEA-0257`).
1. **ALWAYS insert blank column(s) to the right first:** Select the column to the right -> **`Ctrl + Spacebar`** -> **`Ctrl + Shift + +`**. *(Otherwise `Text to Columns` silently overwrites neighboring data!)*
2. Name the new column(s) (e.g., `Region`).
3. Select only the source column data: **`Ctrl + Shift + Down Arrow`**.
4. **`Data > Text to Columns`** -> **`Delimited`** (or **`Fixed width`**) -> choose delimiter (`-`, `,`, `;`, `Tab`, or `Other`) -> check preview -> set **`Text`** data format on any ID/ZIP/phone column -> **`Finish`**.

### 2.4 `Remove Duplicates` (With Key Audit)
1. First copy or flag duplicates visually so you know **what** gets deleted: `Home > Conditional Formatting > Highlight Cells Rules > Duplicate Values`.
2. Or count occurrences with a helper column: `=COUNTIF($A$2:$A$500, A2)`.
3. Click inside the table -> **`Data > Remove Duplicates`** -> check **only the unique key columns** (e.g., `InvoiceID` + `LineNo`, NOT `Notes`!). Note Excel always keeps the **first** occurrence.

### 2.5 Repeating Values Fast (`IDEA-0320` — استغلال الذكاء الاصطناعي)
- **Fill Down:** Select start cell + target range -> **`Ctrl + D`**.
- **Fill Right:** Select start cell + target range -> **`Ctrl + R`**.
- **Double-Click Fill Handle:** Hover bottom-right corner of the active cell (`+` crosshair) and double-click to auto-fill down to match the adjacent column's last row.
- **NEVER** right-click Copy -> Paste row by row!

### 2.6 Find & Replace Power Cleanup (`Ctrl+H`)
- Remove line breaks inside cells: In `Find what`, press **`Ctrl + J`** (looks blank, represents `LF`); leave `Replace with` as single space `" "` -> `Replace All`.
- Strip trailing asterisks/question marks literally: Escape wildcards with **`~`** (`~*`, `~?`, `~~`).
- Remove leading/trailing double spaces quickly: Repeat `"  "` -> `" "` (or better, use `=TRIM(...)`).

---

## 3. Clean Table Visual Layout (14 Formatting Tips — `IDEA-0004`)

**Source:** *14 Excel Formatting Tips (Make Excel BEAUTIFUL!)* (Tiger Spreadsheet Solutions).
1. Insert **buffer columns** (`Ctrl + Spacebar`, `Ctrl + Shift + +`) set to width **`3`** (`Alt + H, W, 3`) and buffer rows (`Shift + Spacebar`, `Ctrl + Shift + +`).
2. Standardize column widths to multiples of **`5` or `7`** (`Alt + H, W, 5/10/15`; repeat across columns using **`F4`**!).
3. Select table (`Ctrl + Shift + Right`, `Ctrl + Shift + Down`) and apply clean sans-serif font (`Segoe UI` or `Arial`).
4. Uppercase headers cleanly: `=UPPER(cell)` -> `Ctrl + R` -> Paste Values (`Ctrl + V, V`), header size **`9`** (`Alt + H, F, S, 9`).
5. Copy formats (`Ctrl + C`, `Ctrl + V, T`), title row gradient (`Alt + H, O, E`).
6. Apply **dark-gray horizontal top/middle/bottom borders only** (`Alt + H, O, E > Border`) — **NEVER** `All Borders` (`Alt + H, B, A`) or heavy black gridlines!
7. Freeze header row + ID column: **`Alt + W, F, F`** (`View > Window > Freeze Panes`).
8. Hide helper columns cleanly when needed: **`Alt + H, O, U, C`**.

---

## 4. Split-Screen Side-by-Side Comparison

**Source:** *تقسيم شاشة ورقة الإكسيل* (المجلة الثقافية).
1. Select the cell directly below headers and beside row IDs.
2. Click **`View > Window > Freeze Panes`**, then **`View > Window > Split`**.
3. Drag the movable divider vertically/horizontally to place distant columns (e.g., `2016` vs `2026` salaries) side by side and write live variance formulas cleanly.
4. Click `Split` again to remove dividers when done.

---

## 5. Mobile Excel & iPad Protection (Long IDs & `E+` Prevention)

**Sources:** `IDEA-0148` (نبذة ابداعية) · `IDEA-0139` (عماد أبل).
- **Prevent `E+` Scientific Notation on 14+ Digit National/Bank IDs:**
  - **Before** typing or pasting digits: Select the column -> **`Home > Number Format > Text`** (or type a leading apostrophe `'10234567890123`). Once Excel stores a 16+ digit ID as a number, digits after the 15th are **permanently zeroed out** (`...000`)!
- **Safe Mobile Workflow:** Tap sheet tab -> **`Color`** to organize -> **`Duplicate`** before testing formulas; apply Header Fill + `Center`/`Middle` alignment.
- **iPad Review Board:** Use `Insert > Shapes` for crisp KPI callouts (`Center` + `Middle` aligned) and `Draw` tab for Apple Pencil markups.

---

## 6. Video-Mined 10-Step Fast Data Triage & Self-Expanding Dropdowns (`v1.5`)

*Distilled from TrumpExcel [`e0TfIbZXPeA`](https://www.youtube.com/watch?v=e0TfIbZXPeA) (`1.93M` views, 10 chapters) & Leila Gharani [`FRiFfKb_B_A`](https://www.youtube.com/watch?v=FRiFfKb_B_A) (`1.11M` views, 13 chapters).*

### 6.1 The 10-Step Non-Power-Query Cleaning Triage (Quick Ad-Hoc Files)
When cleaning a one-off `<10K`-row export directly in-grid (always keep a **`Raw_Backup`** tab untouched first!):
1. **Extra Spaces & Non-Printing Chars:** `=TRIM(CLEAN(SUBSTITUTE(A2, CHAR(160), " ")))` *(handles web-copied NBSP `CHAR(160)` that `TRIM()` alone ignores!)*.
2. **Select & Remove Blank Rows:** `F5 > Special > Blanks` → fill down (`=A2` + `Ctrl+Enter`) OR delete entire rows safely.
3. **Numbers Stored as Text:** Multiply by `1` (`Paste Special > Multiply` from a `1` cell) or `VALUE()` / `Text to Columns > Finish`.
4. **Remove Duplicates:** `Data > Remove Duplicates` (check composite key columns, e.g. `InvoiceNo + Date`!).
5. **Quarantine Errors:** `F5 > Special > Formulas > Errors` → highlight pale red `#FEE2E2` before fixing root causes (never blindly mask with `IFERROR(...,0)`!).
6. **Consistent Case:** `PROPER()` / `UPPER()` / `LOWER()` (then `Paste Values`).
7. **Split Combined Strings:** `Text to Columns` (legacy) or `=TEXTSPLIT(A2, ",")` (M365).
8. **Spell Check (`F7`)** on description/category master lists before PivotTables.
9. **Clear Inherited Slop Formatting:** `Home > Clear > Clear Formats` before converting to `Ctrl+T` Table.
10. **Targeted Find & Replace (`Ctrl+H`)** — e.g., replace `"N/A"`, `"--"`, and trailing commas cleanly!

### 6.2 Self-Expanding Data Validation Dropdowns (`Ctrl+T` + `INDIRECT` Trap!)
- **Problem:** A range dropdown like `=Lists!$A$2:$A$10` **stops updating** when clerks add item #11 below row 10!
- **Trap:** Typing `=tbl_Categories[Name]` directly inside `Data Validation > Source` returns *"There's a problem with this formula"*.
- **Clean Fixes (Pick One):**
  1. **Universal (Excel 2016–365):** Convert the list to a Table (`Ctrl+T`, named `tbl_Categories`), then set Validation Source to **`=INDIRECT("tbl_Categories[Name]")`** (dynamic, zero VBA, survives row inserts!).
  2. **Non-Volatile Preferred (`M365` / Excel 2021+):** Create a Defined Name (`Name Manager`) e.g. `rng_Cats = tbl_Categories[Name]`, then point Data Validation to **`=rng_Cats`** (avoids volatile `INDIRECT` recalculation overhead!).
  3. **Dependent (Cascading) Dropdown:** `=INDIRECT(SUBSTITUTE(A2," ","_"))` referencing named sub-tables, OR M365 `=FILTER(tblItems[Item], tblItems[Category]=A2)` spill helper column + `=$Z$2#`!
- **UX Polish:** Always configure **Input Message** (short hint) AND **Error Alert > Stop** (or `Information` if custom ad-hoc entries are allowed).
