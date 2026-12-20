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

---

## 4. Production VBA & `openpyxl` AutoFit + Safety Padding Helpers

Excel's built-in `Columns.AutoFit` frequently **under-sizes** bold headers, AutoFilter dropdown arrows (`+2.8` chars!), Arabic ligatures (`+3–4` chars!), and wrapped rows. Use these two battle-tested helpers:

### VBA `SmartAutoFitSheet` (Arabic RTL & Filter-Arrow Safe)
```vba
Option Explicit
Public Sub SmartAutoFitSheet(ByVal ws As Worksheet, _
                             Optional ByVal minW As Double = 8#, _
                             Optional ByVal maxW As Double = 46#, _
                             Optional ByVal extraPadChars As Double = 3.5, _
                             Optional ByVal isRtlArabic As Boolean = False)
    Dim col As Range, w As Double, r As Range
    Application.ScreenUpdating = False
    On Error GoTo CleanExit

    ws.Columns.AutoFit
    For Each col In ws.UsedRange.Columns
        w = col.ColumnWidth + extraPadChars + IIf(isRtlArabic, 2#, 0#)
        If w < minW Then w = minW
        If w > maxW Then w = maxW
        col.ColumnWidth = w
    Next col

    ws.Rows.AutoFit
    For Each r In ws.UsedRange.Rows
        If r.RowHeight < IIf(isRtlArabic, 21#, 18#) Then
            r.RowHeight = IIf(isRtlArabic, 21#, 18#)
        Else
            r.RowHeight = r.RowHeight + 4# ' breathing room above/below diacritics & descenders
        End If
    Next r

CleanExit:
    Application.ScreenUpdating = True
End Sub
```

### Python `openpyxl` Safe Width & Wrapped-Height Estimator
```python
import math
from openpyxl.utils import get_column_letter

def estimate_col_width(values, is_bold=False, is_arabic=False, has_filter=False, min_w=8, max_w=48):
    max_len = 0
    for v in values:
        if v is None:
            continue
        s = str(v)
        # Skip raw formulas when estimating; pass formatted display strings where known
        if s.startswith("="):
            continue
        max_len = max(max_len, max(len(line) for line in s.splitlines()) if s else 0)
    mult = 1.18 if is_bold else 1.08
    pad = 2.5 + (3.5 if is_arabic else 0) + (2.8 if has_filter else 0)
    return min(max(round(max_len * mult + pad, 1), min_w), max_w)

def estimate_row_height(text, col_width, font_pt=9.5, is_arabic=False):
    if not text:
        return 21.0 if is_arabic else 18.0
    chars_per_line = max(col_width * (0.78 if is_arabic else 0.92), 6)
    lines = sum(max(1, math.ceil(len(p) / chars_per_line)) for p in str(text).splitlines())
    line_h = font_pt * (1.65 if is_arabic else 1.45)
    return max(lines * line_h + 6, 21.0 if is_arabic else 18.0)
```

---

## 5. BiDi Punctuation & Mixed-Text Hygiene Rules (Arabic + English + Numbers)

1. **Ban `Arabic / English` Slash Clutter on Active UI:** Pick **one active display language** (toggle cleanly via `tbl_i18n`!) — mixing `"إغلاق الوردية / Close Shift"` doubles column width, triggers wrapping collisions, and confuses non-technical cashiers.
2. **Separate Labels from Date/Signature Blanks:** Never concatenate `"التاريخ: ____/____/2026"` inside one merged RTL cell — Excel BiDi flips colons and slashes (`2026/__/__`). Use two side-by-side cells:
   - Label cell: `التاريخ` (`readingOrder=2`, aligned right/start).
   - Input/blank cell: `2026 / ___ / ___` (`readingOrder=1`, aligned center).
3. **Western Digits (`0–9`) vs Eastern Arabic-Indic (`٠–٩`):** Always keep financial ledgers, barcodes, SKUs, and IBANs in Western `0–9` digits (`[$-0000]`) so Excel formulas, OCR, and POS scanners never misread numerals. Only use Arabic-Indic formatting if the client's local legal template explicitly mandates it via `[$-2000000]0`.
4. **PDF Font Embedding Test:** When exporting Arabic PDFs with custom fonts (`Cairo`, `IBM Plex Sans Arabic`), always verify glyphs are connected/shaped (not disconnected reversed letters!) in a rendered PNG. If running on a headless Linux box without Windows fonts, use Chromium HTML-to-PDF or install `fonts-noto-core` / `DejaVu Sans` and verify LibreOffice CTL (`Complex Text Layout`) settings.

---

## 6. Reference Chapter Benchmarks (from `5,417` Mined Video Chapters)
- **Conditional Formatting Formula Mechanics:** [`XHT4paRaY4g`](https://www.youtube.com/watch?v=XHT4paRaY4g) (*Leila Gharani*, `1.29M` views, 12 chapters)
- **4 Smart Custom Number Formatting Ways (`40K`-row speed test):** [`tGY70sdpaLc`](https://www.youtube.com/watch?v=tGY70sdpaLc) (*Leila Gharani*, `1.20M` views, 12 chapters)
- **Interactive Checkboxes & Dynamic Checklists:** [`Jj1iJSnXEG8`](https://www.youtube.com/watch?v=Jj1iJSnXEG8) (*Leila Gharani*, `1.02M` views, 11 chapters)
- **Automated Data Entry Form Typography & Layout:** [`qABzZRI4mEY`](https://www.youtube.com/watch?v=qABzZRI4mEY) (*Kevin Stratvert*, `765K` views, 20 chapters)
