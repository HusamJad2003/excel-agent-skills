# Page Setup, Print Scaling, Multi-Sheet Printing & Stretching

Complete preservation and expansion of prior `excel-shortcuts-and-printing` print craft — zero invented settings, plus `A4` vs `Letter`, RTL headers/footers, and ink-saving checklists.

---

## 1. Professional Print Scaling: `Fit All Columns` vs. `Fit Sheet`

**Sources:** *هنشرح اكسل | الحلقة 5 | مهارات الطباعة كالمحترفين في الاكسل* (Ahmad Ammar — `IDEA-0322`, local video ID `85`); *Stop Your Excel Printing Nightmares! Fix Margins, Scaling & Fit to Page* (Leila Gharani — `427,999` views, https://www.youtube.com/watch?v=SZBRFRoGSFY); *How to Print Excel Sheet* (Kevin Stratvert — `712,606` views, https://www.youtube.com/watch?v=HfwMo6M1XzM); *How to Print Large & Small Excel Tables on A4 Paper* (MyOnlineTrainingHub — `24,398` views, https://www.youtube.com/watch?v=HTzHNucfk1E).

### Canonical 5-Step Recipe (`IDEA-0322` — Ahmad Ammar)
1. **Select exact print scope** (avoid `Ctrl + A` inside huge sheets if printing only a subset) → press **`Ctrl + P`** (`File > Print`).
2. Set **Orientation** to **`Landscape`** (for wide tables) and **Margins** to **`Narrow`** (or custom `0.25–0.4"`).
3. Select explicit **Paper Size** (`Page Layout > Size`): **`A4`** (MENA/Europe/Asia/global, `210×297 mm`) vs **`Letter`** (US/Canada, `8.5×11 in`).
4. Open the **Scaling** dropdown (`No Scaling`) and select:
   - **`Fit All Columns on One Page`** *(PREFERRED default for wide multi-hundred-row tables!)* — keeps every column together horizontally across clean vertical pages. **Monitor the scale `%`:** keep `>= 65%`–`70%` so text remains readable!
   - **`Fit Sheet on One Page`** — use **ONLY** for compact 1-page summaries / dashboards / invoices!
5. Add **`Print Titles`**, **Headers/Footers**, and check **`View > Page Break Preview`** before sending to printer or PDF.

---

## 2. One-Page Fitting & Full-Page Stretching Methods

**Sources:** EasyClick Academy, عبدالرحمن عطا, and اتعلم Ahmed Sobhy (`IDEA-0373`, NB3).

*Scenario: Compact wide tables (e.g., **22 columns × 30 rows**) on one A4 page — or tiny tables stuck in the top-left corner.*

### Method A — Print Scaling Method (EasyClick Academy & عبدالرحمن عطا)
1. Press **`Ctrl + P`** (`File > Print`).
2. Change **Orientation** from `Portrait` to **`Landscape`**.
3. Change **Scaling** from `No Scaling` to **`Fit Sheet on One Page`**.

### Method B — Full-Page Stretching Method (اتعلم Ahmed Sobhy)
*Best when a small table prints too tiny at the top of an A4 page:*
1. Trigger **`Ctrl + P`** once to reveal the **dashed page-break lines** back on the worksheet.
2. Select all table rows and **drag row heights slightly downward** until they approach (**without crossing!**) the horizontal dashed line.
3. **Double-click column boundaries** (or widen uniformly) to fill the page width cleanly while staying inside the vertical dashed line.

---

## 3. Print Area, Print Selection & Multi-Sheet Printing

**Sources:** *How to Set the Print Area in Excel* (EasyClick Academy — `921,110` views, https://www.youtube.com/watch?v=Mrt4v0ysA8w); *How to Print Multiple Sheets in Excel in One Go* (TrumpExcel); *Excel Print Setup Hacks* (Computer Tech Academy — `IDEA-0418`).

| Goal | Exact Steps | Critical Guardrail |
| :--- | :--- | :--- |
| **Set permanent print region** | Highlight cells → `Page Layout > Print Area > Set Print Area` | Clear old area via `Clear Print Area` before printing full sheet |
| **Print one table/chart ad-hoc** | Select cells/chart → `Ctrl + P` → **`Print Selection`** | Never copy a table to a blank sheet just to print it! |
| **Print entire workbook** | `Ctrl + P` → **`Print Entire Workbook`** | Hide `Calc_*` / `sys_*` sheets first! |
| **Print specific multiple tabs** | **`Ctrl + Click`** target tabs → `Ctrl + P` → **`Print Active Sheets`** | **IMMEDIATELY UNGROUP tabs** (click any non-grouped tab or right-click → `Ungroup Sheets`)! |

> **DANGER:** Any value, formula, or formatting change made while worksheet tabs remain grouped via `Ctrl + Click` **silently overwrites the identical cell on EVERY grouped sheet!**

---

## 4. Print Titles, Ink Savings, Page Breaks & Headers/Footers

**Sources:** *Excel Header and Footer: Logo, Page Numbers and All Sheets at Once* (Leila Gharani — `365,812` views, https://www.youtube.com/watch?v=Q6b315vRNrg); *شرح إدراج رأس و تذييل صفحة الإكسيل* (المجلة الثقافية — `182,386` views, https://www.youtube.com/watch?v=R1uiYt0T89I); *How to Remove a Page Break in Excel* (EasyClick Academy — `499,139` views, https://www.youtube.com/watch?v=xdj8tT1X30E); *thenewboston* (`IDEA-0418`).

| Setting | Exact Ribbon Path | Purpose |
| :--- | :--- | :--- |
| **Visual Split Preview** | `View > Page Layout` or `View > Page Break Preview` | Drag blue page-break lines manually |
| **Remove Manual Page Breaks** | `Page Layout > Breaks > Reset All Page Breaks` (or `Remove Page Break`) | Fix stray single-row orphan pages |
| **Hide Non-Essential Columns** | Select column → Right-click `Hide` (or `Alt + H, O, U, C`) | Drop helper/ID cols so font stays huge |
| **Center on Paper** | `Page Layout > Margins > Custom Margins > Center on page: Horizontally / Vertically` | Museum-clean executive alignment |
| **Repeat Header Row** | `Page Layout > Print Titles > Rows to repeat at top` (e.g., `$1:$2`) | Headers repeat at top of every printed page |
| **Repeat ID Column** | `Page Layout > Print Titles > Columns to repeat at left` (e.g., `$A:$B`) | Keeps Employee/SKU column on horizontal overflow |
| **Save Color Ink** | `Page Layout > Print Titles > Sheet tab > Black and white` | Crisp grayscale printouts (no washed-out fills!) |
| **Print Cell Gridlines** | `Page Layout > Sheet Options > Gridlines > Print` | Only when borders are omitted |
| **Dynamic Header / Footer** | `Page Setup > Header/Footer` → `&[Page] of &[Pages]`, `&[File]`, `&[Path]`, `&[Date]` | Audit trail + distributed deck traceability |
| **Company Logo in Header** | `Header/Footer > Insert Picture` (resize via `Format Picture` `<= 0.5"`) | Official letterheads & invoices |

### RTL Arabic Print Header/Footer Mirroring
On Arabic RTL sheets (`rightToLeft = True`):
- **Right Header (`&R`):** Company Name / Logo / Report Title
- **Left Header (`&L`):** Print Date (`&D`) / Reference Number
- **Right Footer (`&R`):** Confidentiality / File Path
- **Left Footer (`&L`):** `صفحة &P من &N` (`Page X of Y`)
- **Paper Check:** Verify `A4` (`PaperSize = 9` in Excel/openpyxl) — NEVER accidentally clip the bottom row when a US `Letter` file hits a MENA/EU `A4` printer!

---

## 5. Pre-Print Audit Checklist (Zero Wasted Paper!)
- [ ] Exact `Print Area` set (`Print Selection` for ad-hoc extracts).
- [ ] Paper size explicitly matches recipient region (`A4` vs `Letter`).
- [ ] Orientation matches aspect ratio (`Landscape` wide, `Portrait` tall).
- [ ] `Fit All Columns on One Page` (`>= 65%` scale!) for tables, `Fit Sheet on One Page` ONLY for 1-page briefs.
- [ ] `Print Titles` configured on multi-page tables.
- [ ] **Zero `###`**, zero clipped Arabic text, zero orphan last column/row.
- [ ] **Tabs UNGROUPED** if `Ctrl+Click` was used!

---

## 6. Print Readability Floor, Thermal POS Receipts (`58/80mm`), Labels & Watermarks

*Added in `v1.4` after auditing real-world wholesale/POS workbook prints (`Excel For Freelancers` POS `9.3M`, `المجلة الثقافية` 1-page print `1.1M`, `Chester Tugwell` Labels `565K`).*

### 6.1 Print Readability Floor (`>= 70%` Scale / `>= 8 pt` Effective Font!)
- **HARD BAN:** Never squeeze `15–22` raw English `snake_case` columns onto `1` landscape `A4` page (`Fit All Columns = 1, Fit Tall = 1`) — that shrinks text to `~4 pt` unreadable dust!
- **Fix:** Either (a) set a dedicated **Executive Print Summary Area** (`8–11` human-readable columns, `fitToWidth = 1`, `fitToHeight = 0`, `Print Titles` repeated), OR (b) split **Ledger** (multi-page) from **Summary** (1-page dashboard/audit brief). Always check effective scale `%` inside `Ctrl+P` (`>= 70%` for A4 reports!).

### 6.2 Thermal POS Receipts (`58mm` & `80mm` Continuous Roll)
| Spec | `58mm` Thermal Roll | **`80mm` Thermal Roll (Standard POS)** |
| :--- | :--- | :--- |
| **Printable Width** | `~48mm` (`~26–28` Excel chars total) | **`~72mm`** (`~38–40` Excel chars total) |
| **Margins (in)** | `L/R = 0.06`, `T/B = 0.1` | `L/R = 0.10`, `T/B = 0.15` |
| **Scaling** | `fitToWidth = 1`, **`fitToHeight = 0`** (auto roll height!) | `fitToWidth = 1`, **`fitToHeight = 0`** (separate `Print Area`!) |
| **Required Sections** | Store header + Invoice/Date/Time/Cashier + **itemized lines (Item · Qty · Price · Total)** + Subtotal/Discount/Tax/Paid/Change + Barcode/QR + Thank-you | Same + **Cash vs Bank vs Credit split**! |
- **SEPARATE** Sales Receipt (`Receipt_80mm`) from Shift Handover Slip (`ShiftSlip_80mm`) — never stack two unrelated receipts inside one `fitToHeight=1` A4 box!

### 6.3 Barcode / Shipping Labels (`A4` Sticker Sheets & `Zebra`) & Watermarks
- **Labels:** Store clean list (`SKU | Name | Price | *Barcode*`) in Excel; print via Word `Mailings > Start Mail Merge > Labels` (exact Avery/thermal grid) OR fixed-height `Zebra 4×6"` / `50×25mm` Excel print template with `0` margins, `100%` scale, pure `#000000` on `#FFFFFF`.
- **Watermarks (`PAID` / `DRAFT` / `مسودة` / `ملغاة`):** Insert semi-transparent rotated Shape/WordArt (or Header picture via `Page Layout > Print Titles > Header/Footer > Custom Header > Picture` with `Washout`!) — never bake solid gray fills behind table numbers.

### 6.4 BiDi-Safe Official Vouchers & Signature Blocks (Arabic RTL)
- **Never** mix Arabic prose + trailing colon + English parentheses + `____/____/2026` inside one merged cell — Excel BiDi flips colons (`:(Owner Approval)`) and scrambles date slashes!
- **Rule:** Place the Arabic label in its own cell (`readingOrder = 2`), English code/date blank/signature line in a **separate LTR cell** (`readingOrder = 1`, e.g., `2026 / ___ / ___`).
- **Fill `82–92%`** of Portrait A4 vouchers cleanly: Header → Shift/Doc Metadata → **Full Breakdown Table** (e.g., cash denominations `200..0.50`) → Reconciliation → Notes → 3 Signature Boxes!
