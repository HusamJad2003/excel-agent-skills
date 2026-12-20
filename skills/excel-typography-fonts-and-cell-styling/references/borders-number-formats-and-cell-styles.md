# Borders, Custom Cell Styles, 4-Section Number Formats & Whitespace

Visual polish rules separating consulting-grade Excel models from default grid dumps.

---

## 1. Border Restraint Hierarchy (Ban `All Borders`!)

- **Data Rows:** **Bottom hairline ONLY** (`thin`, `#E2E8F0`) — zero vertical cell cages!
- **Table Headers:** Solid dark fill `#0F172A` + optional **medium bottom accent** (`#0F766E`).
- **Subtotal / Grand Total Rows:** **Top thin `#0F172A` + Bottom double `#0F172A`** (classic accounting sign-off!).
- **KPI / Module Cards:** Thin outer `#CBD5E1` box + **medium top accent bar (`2–3 pt`)** — clean modern card feel.
- **Editable Input Cells:** Soft `#EFF6FF` fill + `#93C5FD` thin border (visually distinct from locked formulas).
- **Whitespace Rule:** Keep **`>= 25%` visual breathing room** on dashboards and Home hubs; turn **Gridlines OFF** (`Alt + W, V, G`) on every presentation/UI sheet.

---

## 2. Reusable Custom Cell Styles (`Home > Cell Styles > New Cell Style`)

Define **6 workbook-level styles** once so formatting updates globally in seconds:
1. `S_Input` — `#1D4ED8` font, `#EFF6FF` fill, `#93C5FD` border, **Unlocked**.
2. `S_Calc` — `#0F172A` font, no fill, bottom hairline `#E2E8F0`, **Locked**.
3. `S_Link` — `#047857` font (cross-sheet link), bottom hairline `#E2E8F0`, **Locked**.
4. `S_KPI_Val` — `Segoe UI` `18 pt` Bold `#0F172A`, `indent=1`, tabular format.
5. `S_Total` — Bold `#0F172A`, `#CCFBF1` soft fill, top thin + bottom double border.
6. `S_Note` — `8 pt` Italic `#475569`, wrapped.

---

## 3. Master 4-Section Custom Number Format Grammar

Syntax: **`Positive ; Negative ; Zero ; Text`**

| Pattern | Exact Code | Sample Raw → Display |
| :--- | :--- | :--- |
| Clean accounting USD | `$#,##0;($#,##0);"-"` | `-420` → `($420)` · `0` → `-` |
| Compact auto `M` vs `K` | `[>=1000000]$#,##0.0,,"M";[>=1000]$#,##0,"K";$#,##0` | `2450000` → `$2.5M` |
| Colored delta arrows | `[Color10]"▲ "+0.0%;[Red]"▼ "-0.0%;0.0%` | `0.142` → `▲ +14.2%` |
| Hide distracting zeros | `#,##0;(#,##0);""` | `0` → *(blank)* |
| Bilingual SAR currency | `#,##0.00 "ر.س"` | `14500` → `14,500.00 ر.س` |
| Zero-padded ID code | `"INV-"00000` | `42` → `INV-00042` |
| True elapsed hours `>24h` | `[h]:mm:ss` | `1.625` → `39:00:00` |
| Safe long ID / Phone | **Format as `Text` (`@`) BEFORE entry** | `4532019876543210` (no `E+`) |
| Unambiguous date | `yyyy-mm-dd` or `ddd, dd-mmm-yyyy` | `2026-12-20` |
| Text wrapper | `"Note: "@` | `Approved` → `Note: Approved` |

---

## 4. Video-Mined Custom Format vs Conditional Formatting (`40,000`-Row Speed Rule)

*Distilled from Leila Gharani's chaptered masterclass [`tGY70sdpaLc`](https://www.youtube.com/watch?v=tGY70sdpaLc) (`1.20M` views, 12 chapters) & [`Jj1iJSnXEG8`](https://www.youtube.com/watch?v=Jj1iJSnXEG8) (`1.02M` views, 11 chapters).*

1. **Why Custom Number Formats Beat Conditional Formatting on Big Tables:** Conditional Formatting re-evaluates rules on every scroll/edit across `40,000+` rows, causing lag and file bloat. **Custom Number Formats evaluate inside the display layer** — near-zero CPU overhead, instant scrolling, and **the underlying cell stays a true numeric value** for `SUM`/`AVERAGE`/PivotTables!
2. **Built-in Color Bracket Palette (WCAG-Safer Choices):**
   - Prefer **`[Color10]`** (dark green, readable on white!) instead of neon `[Green]`.
   - Use **`[Red]`** or **`[Color9]`** (dark maroon) for negative variance.
   - Use **`[Color5]`** (royal blue) or **`[Color23]`** (muted gray) for zeros/baseline notes.
3. **25 Battle-Tested Production Custom Formats (Copy-Ready):**

| Use Case | Exact Excel Format String | Sample Raw → Display |
| :--- | :--- | :--- |
| Variance + arrows (dark green / red) | `[Color10]"▲ "+#,##0.0;[Red]"▼ "-#,##0.0;[Color23]"—"` | `-18.4` → `▼ -18.4` |
| Variance % (KPI delta badge) | `[Color10]"▲ "+0.0%;[Red]"▼ "-0.0%;0.0%` | `0.087` → `▲ +8.7%` |
| Positive/Negative/Zero ILS (`₪`) | `#,##0.00 "₪";-#,##0.00 "₪";"0.00 ₪"` | `4925` → `4,925.00 ₪` |
| Signed cash variance ILS (`₪`) | `+#,##0.00 "₪";-#,##0.00 "₪";"0.00 ₪"` | `-75` → `-75.00 ₪` |
| USD Millions / Thousands / Units auto | `[>=1000000]$#,##0.0,,"M";[>=1000]$#,##0,"K";$#,##0` | `1450000` → `$1.5M` |
| Hide zeros completely (clean tables) | `#,##0;-#,##0;;@` | `0` → *(blank)* |
| Accounting USD with aligned `()` | `_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)` | `-42` → `$ (42.00)` |
| Multiples (EV/EBITDA, Debt/Equity) | `0.0"x";(0.0"x");"—"` | `12.4` → `12.4x` |
| Basis points (bps) | `+0" bps";-0" bps";"0 bps"` | `25` → `+25 bps` |
| Arabic quantity with unit suffix | `#,##0 "قطعة";-#,##0 "قطعة";"—"` | `120` → `120 قطعة` |
| Carton + units tag | `#,##0 "كرتون"` | `45` → `45 كرتون` |
| Conditional low-stock alert in-cell | `[<=10][Red]#,##0" ⚠";[>10][Color10]#,##0" ✓"` | `7` → `7 ⚠` |
| Conditional pass/fail text proxy | `[=1][Color10]"✓ PASS";[=0][Red]"✗ FAIL";"PENDING"` | `1` → `✓ PASS` |
| Leading-zero PO number | `"PO-"000000` | `412` → `PO-000412` |
| Leading-zero invoice (year prefix) | `"INV-2026-"0000` | `70` → `INV-2026-0070` |
| US Phone (numeric safe display) | `(000) 000-0000` | `2125550199` → `(212) 555-0199` |
| International date ISO | `yyyy-mm-dd` | `2026-12-20` |
| Shift timestamp | `yyyy-mm-dd hh:mm` | `2026-12-20 14:00` |
| Elapsed duration `>24h` | `[h]:mm:ss` | `1.5` → `36:00:00` |
| Decimal hours display | `0.00" hrs"` | `7.5` → `7.50 hrs` |
| Text required prefix (still text!) | `"REF: "@` | `TX-99` → `REF: TX-99` |
| Force invisible cell (helper keys) | `;;;` | `secret` → *(hidden visually only — NOT security!)* |
| Percentages without `%` sign (rate) | `0.0` | `4.2` → `4.2` |
| Days remaining countdown | `0" days";0"d overdue";"TODAY"` | `-3` → `3d overdue` |
| Arabic day & month | `[$-0401]dddd, dd mmmm yyyy` | Locale-safe Arabic date |

> **Pitfall:** `;;;` only hides text visually (still visible in the Formula Bar and readable via copy-paste!). Never use it to conceal passwords or sensitive PII.

---

## 5. Interactive Checkboxes (`Form Control` vs Modern Microsoft 365 Checkboxes)

From [`Jj1iJSnXEG8`](https://www.youtube.com/watch?v=Jj1iJSnXEG8):
- **Modern M365 (`Insert > Checkbox`):** True in-cell boolean (`TRUE`/`FALSE`), zero floating-shape anchor drift on RTL sheets, works seamlessly with `FILTER`, `COUNTIF`, and Conditional Formatting!
- **Legacy Form Control Checkbox (Excel 2016–2021):** Copying down **keeps every checkbox linked to the SAME cell** — a classic trap! Always assign unique `LinkedCell` values via VBA loop:
  ```vba
  Public Sub RebindCheckboxesToColumn(ByVal ws As Worksheet, ByVal targetCol As String)
      Dim cb As CheckBox, r As Long
      For Each cb In ws.CheckBoxes
          r = cb.TopLeftCell.Row
          cb.LinkedCell = targetCol & r
      Next cb
  End Sub
  ```
- **Task-Completion Strikethrough Rule:** Conditional Formatting formula `=$A2=TRUE` (lock column `$A`, NOT `$A$2`!) → Font `Strikethrough`, muted `#64748B`, soft `#F8FAFC` fill.
- **Live Open-Tasks Spill:** `=FILTER(B2:D50, A2:A50=FALSE, "All tasks complete ✓")`.

---

## 6. Clean Financial Statement Border Recipe (No `All Borders`!)

| Row Type | Top Border | Bottom Border | Vertical Borders | Fill |
| :--- | :--- | :--- | :--- | :--- |
| Column Header | Thin `#334155` | Medium `#0F766E` | Hairline `#334155` (optional) | `#0F172A` |
| Standard Detail Row | None | Hairline `#E2E8F0` | **None** | `#FFFFFF` (zebra `#F8FAFC`) |
| Group Subtotal | Thin `#94A3B8` | Thin `#0F172A` | None | `#F1F5F9` |
| Grand Total / Net Income | Thin `#0F172A` | **Double `#0F172A`** | None | `#ECFDF5` |
| Variance / Audit Alert | Thin `#FCA5A5` | Thin `#FCA5A5` | None | `#FEF2F2` |

---

## 7. Quick Formatting QA Checklist (Before Sharing or PDF Export)
- [ ] Zero `All Borders` cages on data rows; zero neon `#00FF00` / `#FFFF00` fills.
- [ ] Every numeric column displays **zero `###`** at both `100%` screen zoom and `Ctrl+P` Print Preview.
- [ ] Arabic prose uses `readingOrder=2`; IDs/IBANs/dates/negative codes use `readingOrder=1`.
- [ ] Reusable `S_Input`, `S_Calc`, `S_Link`, `S_Total`, `S_KPI_Val`, `S_Note` cell styles applied consistently.
- [ ] Custom Number Formats keep raw values numeric (never `TEXT()` inside calculation columns!).
