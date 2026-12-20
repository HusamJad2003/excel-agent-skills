# Excel Font Pairings, Script Safety, Scales & Alignment

Font selection, sizing ratios, row heights, and multilingual alignment engineered to render identically across Windows Excel, macOS Excel, Excel for Web, and PDF export.

---

## 1. Cross-Platform Script-Safe Font Matrix

| Script / Locale | Primary UI Font (Installed Default) | Modern Brand Alternative | Code / Formula / SKU Font | Min Row Height (Body) |
| :--- | :--- | :--- | :--- | :---: |
| **English / European (LTR)** | **`Segoe UI`** or **`Aptos`** | `Calibri`, `Arial`, `Inter`* | `Consolas` / `Courier New` | `18–20 pt` |
| **Arabic / Bilingual EN-AR (RTL)** | **`Segoe UI`** or **`Arial`** | `Tahoma`, `Cairo`*, `IBM Plex Sans Arabic`* | `Consolas` (`readingOrder=1`) | **`21–24 pt`** |
| **Hebrew (RTL)** | `Segoe UI` or `Arial` | `Heebo`*, `Noto Sans Hebrew`* | `Consolas` | `20–22 pt` |
| **Chinese / Japanese / Korean (CJK)** | `Microsoft YaHei` / `Yu Gothic` / `Malgun Gothic` | `Noto Sans CJK`* | `Consolas` | **`23–26 pt` (`+25–30%`)** |
| **Hindi / Bengali / Thai (Indic/SEA)** | `Nirmala UI` / `Leelawadee UI` | `Noto Sans Devanagari/Thai`* | `Consolas` | **`24–28 pt` (`+30%`)** |

*\*Custom fonts require local install on every viewer's machine; **PDF export** embeds glyphs cleanly, while `.xlsx` sharing falls back to `Arial`/`Calibri` if missing.*

---

## 2. Executive Modular Type Scale

| Workbook Element | Size (pt) | Weight | Tracking / Case | Row Height | Alignment |
| :--- | :---: | :--- | :--- | :---: | :--- |
| **Sheet Hero Banner Title** | `16–18` | Bold | Title Case / Uppercase | `32–36 pt` | Start (`indent=1`) |
| **KPI Hero Number** | `17–24` | Bold | Tabular digits | `28–34 pt` | Start (`indent=1`) or Right |
| **KPI Micro Label** | `8–8.5` | Bold | UPPERCASE, muted `#64748B` | `16–18 pt` | Start (`indent=1`) |
| **Section Header Bar** | `10.5–11` | Bold | Sentence Case | `22–24 pt` | Start (`indent=1`) |
| **Table Column Header** | `9–9.5` | Bold | Crisp 1–2 lines | `24–28 pt` | Center or match column |
| **Table Data Cell** | `9–9.5` | Regular | Clean normal | `19–22 pt` | Text Start · Num End · Code Center |
| **Totals / Net Row** | `9.5–10` | Bold | Clear contrast | `23–25 pt` | Same as column |
| **Footnote / Caption / Source** | `7.5–8` | Italic | `#64748B` | `14–16 pt` | Start |

---

## 3. `###`-Free Width & Height Formula Rules

1. **Numeric Column Width:** `max_formatted_chars * 1.18 + 2.5` (count `$`, `,`, `.00`, negative `()`, currency suffix like ` ر.س`, and bold weight `+10%`!).
2. **Arabic / Wrapped Prose:** add **`+4 to +5` chars** buffer beyond visual estimate; calculate wrapped height as `ceil(chars / (col_width * 0.85)) * 14 + 8` pt.
3. **Padding Gutters:** Add blank narrow spacer columns (`width = 2.0–2.5`) on left/right canvas edges and between dashboard cards instead of cramming data against the scrollbar or margin!
4. **BiDi Mixed Cells:** Keep SKUs, Invoice IDs, Emails, IBANs, Dates (`yyyy-mm-dd`), and Phone numbers in dedicated columns with **`readingOrder = 1` (LTR)** even on `rightToLeft = True` sheets!
5. **Avoid `Shrink to Fit`:** Never let critical financial digits shrink to `5 pt` — widen the column or use compact `$#,##0,"K"` / `$#,##0.0,,"M"` scaling!
