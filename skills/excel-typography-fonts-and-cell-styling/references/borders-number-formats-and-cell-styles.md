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
