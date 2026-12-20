# Headless Programmatic Excel Engineering: `openpyxl`, `xlsxwriter` & `xlwings`

Production Python patterns for building executive-grade, Arabic RTL-ready, formula-accurate `.xlsx` workbooks without manual clicking — plus safe recalculation and visual verification.

---

## 1. Library Selector Matrix

| Library | Read Existing `.xlsx`? | Write New `.xlsx`? | Preserves Macros/Charts? | Speed (100k rows) | Best Use Case |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`openpyxl`** | **Yes** | **Yes** | Good (`keep_vba=True` for `.xlsm`) | Medium | Templates, editing existing workbooks, Tables, Charts, Data Validation, RTL, CF |
| **`xlsxwriter`** | No (write-only) | **Yes** | N/A | **Very Fast** (`constant_memory`) | High-volume reports, crisp charts, sparklines, rich formatting, zero-memory exports |
| **`xlwings`** | **Yes** (Live Excel COM) | **Yes** | **100% Native** | Medium (COM IPC) | Windows/Mac live Excel automation, refreshing Power Query/PivotTables, exact PDF export |
| **`pandas`** (`to_excel`) | Via `openpyxl`/`calamine` | Via `openpyxl`/`xlsxwriter` | No | Fast (`calamine` read!) | Quick tabular I/O — ALWAYS hand off formatting/charts to `openpyxl` or `xlsxwriter` engine |

*Tip:* Reading huge `.xlsx` inputs? `pd.read_excel("big.xlsx", engine="calamine")` (Rust `python-calamine`) is **5–15× faster** than `openpyxl`!

---

## 2. Production `openpyxl` Blueprint (RTL + Table + Formula + Validation + Chart + CF + Print)

CRITICAL XML RULES:
1. **English function names ONLY** inside formulas (`=SUMIFS(...)`, `,` separator) — Excel translates automatically for Arabic/French/German UI users!
2. **Dynamic array functions** (`XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `LET`, `LAMBDA`) require the **`_xlfn.`** prefix inside raw `.xlsx` XML (`=_xlfn.XLOOKUP(...)`), or Excel displays `#NAME?`! Stick to classic `INDEX/MATCH`, `SUMIFS`, `COUNTIFS`, `IFERROR` for universal compatibility when generating via `openpyxl`.
3. **Strings beginning with `=`/`+`/`-`/`@`** from untrusted inputs MUST be stored safely with `cell.data_type = 's'` (or prefixed `'`) to block formula injection.
4. **`openpyxl` does NOT evaluate formulas!** Formula cached values remain `None` until opened/recalculated by Excel COM or LibreOffice headless.

```python
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

def build_sales_inventory_book(out_path: str, arabic_rtl: bool = False) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory"

    # 1. Sheet View: RTL mirror + clean gridlines off on UI tabs
    sv = ws.views.sheetView[0]
    sv.rightToLeft = bool(arabic_rtl)
    sv.showGridLines = True

    # 2. Corporate Design Tokens (Excel Green #185C37 + Slate #0F172A)
    navy_fill = PatternFill("solid", fgColor="0F172A")
    green_fill = PatternFill("solid", fgColor="185C37")
    red_fill = PatternFill("solid", fgColor="FEE2E2")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    thin_gray = Side(style="thin", color="CBD5E1")
    border_all = Border(left=thin_gray, right=thin_gray, top=thin_gray, bottom=thin_gray)

    title_txt = "مراقبة المخزون" if arabic_rtl else "Inventory Control Report"
    headers = (
        ["رمز الصنف", "المنتج", "الفئة", "المتوفر", "المباع", "المتاح", "حد الطلب", "الحالة"]
        if arabic_rtl else
        ["SKU", "Item", "Category", "InHand", "Sold", "Available", "Reorder", "Status"]
    )
    ok_lbl = "متوفر" if arabic_rtl else "OK"
    re_lbl = "إعادة طلب" if arabic_rtl else "REORDER"

    # Title Banner
    ws.merge_cells("A1:H1")
    ws["A1"] = title_txt
    ws["A1"].font = Font(name="Segoe UI", size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="right" if arabic_rtl else "left", vertical="center")
    ws.row_dimensions[1].height = 34

    # Header Row (Row 3)
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col, value=h)
        c.font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
        c.fill = green_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border_all
    ws.row_dimensions[3].height = 24

    # Sample Data Rows (SKU strictly Text '@'!)
    rows = [
        ("00101", "Coffee Beans 1kg", "Beverage", 120, 95, 30),
        ("00102", "Green Tea Box",    "Beverage",  80, 20, 25),
        ("00103", "Olive Oil 1L",     "Pantry",    40, 32, 15),
        ("00104", "Ceramic Cup",      "Kitchen",   60, 12, 10),
    ]
    for i, (sku, item, cat, in_h, sold, reord) in enumerate(rows, start=4):
        c_sku = ws.cell(row=i, column=1, value=str(sku))
        c_sku.number_format = "@"
        c_sku.data_type = "s"  # safe text guard!

        ws.cell(row=i, column=2, value=item)
        ws.cell(row=i, column=3, value=cat)
        ws.cell(row=i, column=4, value=in_h).number_format = "#,##0"
        ws.cell(row=i, column=5, value=sold).number_format = "#,##0"
        # Pure English formula names!
        ws.cell(row=i, column=6, value=f"=D{i}-E{i}").number_format = "#,##0"
        ws.cell(row=i, column=7, value=reord).number_format = "#,##0"
        ws.cell(row=i, column=8, value=f'=IF(F{i}<=G{i},"{re_lbl}","{ok_lbl}")')

        for col in range(1, 9):
            cell = ws.cell(row=i, column=col)
            cell.font = Font(name="Segoe UI", size=10, color="0F172A")
            cell.border = border_all
            if col in (1, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[i].height = 22

    last_row = 3 + len(rows)

    # 3. Official Excel Table (Ctrl+T equivalent)
    tbl = Table(displayName="tblInventory", ref=f"A3:H{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight9", showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(tbl)

    # 4. Data Validation Dropdown on Category column
    dv = DataValidation(type="list", formula1='"Beverage,Pantry,Kitchen,Other"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"C4:C100")

    # 5. Conditional Formatting Alerts on Status
    ws.conditional_formatting.add(
        f"H4:H{last_row}",
        CellIsRule(operator="equal", formula=[f'"{re_lbl}"'], fill=red_fill,
                   font=Font(bold=True, color="991B1B"))
    )
    ws.conditional_formatting.add(
        f"H4:H{last_row}",
        CellIsRule(operator="equal", formula=[f'"{ok_lbl}"'], fill=ok_fill,
                   font=Font(bold=True, color="166534"))
    )

    # 6. Native Bar Chart (Available vs Reorder)
    chart = BarChart()
    chart.type = "col"
    chart.title = "Available vs Reorder"
    chart.y_axis.title = "Units"
    data = Reference(ws, min_col=6, max_col=7, min_row=3, max_row=last_row)
    cats = Reference(ws, min_col=2, min_row=4, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].graphicalProperties.solidFill = "185C37"
    chart.series[1].graphicalProperties.solidFill = "D97706"
    chart.width, chart.height = 17, 9
    ws.add_chart(chart, "A10")

    # 7. Column Widths (+25% buffer prevents ###!) & Freeze Panes
    widths = [12, 24, 14, 12, 12, 13, 12, 15]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A4"

    # 8. 1-Page Print Setup (A4 Landscape)
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = f"A1:H26"

    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
```

---

## 3. High-Volume Streaming with `xlsxwriter`

Use `xlsxwriter` for **50k–1M+ rows**, embedded Sparklines, rich text runs, and crisp chart styling:

```python
import xlsxwriter

wb = xlsxwriter.Workbook("big_export.xlsx", {"constant_memory": True, "strings_to_formulas": False})
# strings_to_formulas=False blocks formula injection on untrusted strings!
ws = wb.add_worksheet("Ledger")
ws.right_to_left()  # Arabic RTL (omit for LTR!)
hdr_fmt = wb.add_format({"bold": True, "bg_color": "#0F172A", "font_color": "#FFFFFF"})
num_fmt = wb.add_format({"num_format": "#,##0.00"})

ws.write_row(0, 0, ["EntryNo", "Description", "Debit", "Credit"], hdr_fmt)
for r in range(1, 50001):
    ws.write_string(r, 0, f"JE-{r:06d}")
    ws.write_string(r, 1, "=untrusted text stays text!")
    ws.write_number(r, 2, 100.0, num_fmt)
    ws.write_number(r, 3, 100.0, num_fmt)

ws.write_formula(50001, 2, "=SUM(C2:C50001)", num_fmt)
ws.write_formula(50001, 3, "=SUM(D2:D50001)", num_fmt)
wb.close()
```

---

## 4. Live Excel COM Automation & PDF Export (`xlwings` / `pywin32`)

**Rule:** Always isolate headless Excel COM inside `try ... finally` so no orphaned `EXCEL.EXE` leaks in Task Manager!

```python
import xlwings as xw

def recalc_audit_and_export_pdf(xlsx_path: str, pdf_path: str) -> list[str]:
    """Recalculate all formulas via real Excel, scan for errors, export clean PDF."""
    errors = []
    err_tokens = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")
    app = xw.App(visible=False, add_book=False)
    try:
        app.display_alerts = False
        app.screen_updating = False
        wb = app.books.open(xlsx_path)
        try:
            wb.app.calculate_full_rebuild()
            for sh in wb.sheets:
                used = sh.used_range.value
                if used is None:
                    continue
                grid = used if isinstance(used, list) else [[used]]
                if grid and not isinstance(grid[0], list):
                    grid = [grid]
                for r_i, row in enumerate(grid, start=1):
                    for c_i, val in enumerate(row, start=1):
                        if isinstance(val, str) and any(t in val for t in err_tokens):
                            errors.append(f"{sh.name}!R{r_i}C{c_i}={val}")
            wb.save()
            wb.to_pdf(pdf_path)
        finally:
            wb.close()
    finally:
        app.quit()
    return errors
```

*(Cross-platform Linux/CI alternative when Excel isn't installed: `libreoffice --headless --convert-to xlsx --outdir /tmp/out input.xlsx` to recalculate formulas, then `--convert-to pdf` + `pdftoppm -png` to inspect visually!)*

---

## 5. Final Verification Checklist for Code-Built Workbooks
1. [ ] `openpyxl.load_workbook(path, data_only=True)` after LibreOffice/Excel recalc shows **real calculated values** (zero `None` on formula cells).
2. [ ] Zero `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, or `###` across every tab.
3. [ ] Text IDs/SKUs/Barcodes/IBANs retain leading zeros (`data_type == 's'`, `number_format == '@'`).
4. [ ] Dynamic formulas use `_xlfn.` where required (or classic `INDEX/MATCH` + `SUMIFS` for universal openability).
5. [ ] Arabic/RTL tabs display sidebar on the **right**, connected shaping, and clean `A4` 1-page PDF print layout inspected as PNG.
6. [ ] Zero orphaned `EXCEL.EXE` processes left running.

---

## 7. Open-Source Spreadsheet Engine Selection Matrix (`v1.6` Verified Ecosystem)

Pick the **exact right engine** instead of forcing `openpyxl` onto every stack — see [`docs/research/excel-gsheets-studies-and-oss-projects.md`](../../../docs/research/excel-gsheets-studies-and-oss-projects.md):

| Stack / Goal | Winning Library / Repo | Strengths | Watch-Out |
| :--- | :--- | :--- | :--- |
| **Python: Read/Edit Styled `.xlsx`** | **`openpyxl`** | Preserves existing templates, styles, tables, CF | Does **not** recalculate formulas; must prefix `_xlfn.` for modern M365 funcs |
| **Python: Fast High-Volume New `.xlsx`** | **`XlsxWriter`** | Blazing speed, native Excel charts, rich conditional formatting, streaming `constant_memory` | **Write-only** (cannot modify existing workbooks) |
| **Python ↔ Desktop Excel COM** | **`xlwings`** (`xlwings/xlwings`) | Native recalc, PDF export, VBA invocation, Python UDFs | Requires desktop Excel installed |
| **Python ↔ Google Sheets** | **`gspread`** (`burnash/gspread`) | Clean Pythonic Sheets API wrapper (batch reads/writes) | Respect **`300 rpm`** API quota + `429` backoff |
| **Node/TS: Fast Multi-Format Parse** | **`SheetJS`** (`xlsx`) | `XLSX`, `XLSB`, `XLS`, `ODS`, `CSV` at extreme speed | Community npm lags CDN; rich styling needs Pro |
| **Node/TS: Richly Styled Reports** | **`ExcelJS`** (`exceljs/exceljs`, MIT) | Great borders, fills, images, data validation, streaming | Larger bundle / slower on 500K-row dumps |
| **C# / .NET Server `.xlsx`** | **`ClosedXML`** (`ClosedXML/ClosedXML`) | Clean OOP API over OpenXML SDK, zero Excel needed | Server-only (`.NET`) |
| **Self-Hosted Web Grid UI** | **`Univer`** (`dream-num/univer`) | Full collaborative Google-Sheets-like browser UI | Modern replacement for **archived `Luckysheet`** |

**Rule of Thumb for Agent Deliverables:** Generate with **`openpyxl` / `XlsxWriter`** → ALWAYS verify formula results & PNG renders via **Excel COM (`xlwings` / `pywin32`)** (or LibreOffice headless on Linux) → check **`0` formula errors + `0` `###` + `0` stray processes**!
