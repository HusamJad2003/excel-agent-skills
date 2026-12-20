# Forensic Workbook Audit, `defusedxml` Hardening & Headless Recalculation

Institutional spreadsheet auditing runbook covering `Selection`, `Sheet`, and `Full Model` scopes — inspired by `anthropics/financial-services` (`audit-xls`) and `skillsaas/microsoft-excel` XML safety practices.

---

## 1. Three Audit Scopes (Choose Explicitly Before Scanning)

| Scope | Target | Typical Time | Key Checks |
| :--- | :--- | :--- | :--- |
| **`Selection`** | Single range / formula block | 1–2 min | Off-by-one `SUM`, buried constant, wrong `$` anchor, `#DIV/0!`, hidden decimal rounding |
| **`Sheet`** | One tab (e.g., `04_3Stmt` or `VAT`) | 5–10 min | Row formula consistency (R1C1 pattern!), unit/scale headers, Totals vs sub-sum reconciliation, hidden rows/cols |
| **`Full Model`** | Entire `.xlsx`/`.xlsm` workbook | 15–30 min | All of the above + `xlSheetVeryHidden` tabs, external `[1]` broken links, `Defined Names` errors, circular refs, VBA presence, `BS/CF/TB` balance ties, XML bomb safety |

---

## 2. Top 10 Forensic Failure Modes (Severity Ranked)

| # | Failure Mode | Severity | Example Signature | How to Catch |
| :--- | :--- | :---: | :--- | :--- |
| 1 | **Formula Error** | `CRITICAL` | `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, `#CALC!` | Full recalculated value scan across EVERY tab (incl. hidden!) |
| 2 | **Buried Hardcode in Formula** | `CRITICAL` | `=SUM(B2:B10)*1.15 + 42500` | Regex scan formulas for literal numeric constants outside `0`/`1`/`100`/`12`/`365` |
| 3 | **Hardcoded Override in Formula Row** | `CRITICAL` | Years 1–3 `=C12*(1+$B$4)`, Year 4 typed `148000`! | Compare normalized R1C1 signature left-to-right across every numeric row |
| 4 | **Off-by-One `SUM` / Truncated Range** | `CRITICAL` | Rows 2–15 populated, Total = `=SUM(B2:B14)` | Check adjacency directly above/below/left/right of every `SUM()`/`AVERAGE()` |
| 5 | **Unit / Scale Drift** | `HIGH` | Tab A header says `$M`, Tab B pulls raw `$` (1,000,000× error!) | Verify subtitle scale tags + order-of-magnitude check on cross-sheet links |
| 6 | **Double-Counted Subtotal** | `HIGH` | `=SUM(B2:B12)` includes `B6` subtotal row | Scan formula ranges for cells inside the range that contain `SUM`/`SUBTOTAL` |
| 7 | **Hidden / `VeryHidden` Tabs & Rows** | `HIGH` | Old scenario or draft ledger silently feeds a KPI | Enumerate `ws.sheet_state` (`visible`/`hidden`/`veryHidden`) & `hidden` row/col dims |
| 8 | **Broken External Links / Dead Names** | `MEDIUM` | `[1]Sheet1!A1`, Named Range pointing to `#REF!` | Inspect `wb._external_links` & `wb.defined_names` |
| 9 | **Volatile / Slow Functions** | `MEDIUM` | `INDIRECT`, `OFFSET`, `NOW`, `TODAY` inside 10k rows | Flag count of volatile tokens per sheet |
| 10 | **Leading-Zero / Text-Number Traps** | `MEDIUM` | `"1,250"` stored as string excluded silently by `SUM()` | Check `data_type == 's'` on numeric columns matching `^-?[\d,]+(\.\d+)?$` |

---

## 3. Safe `defusedxml` Pre-Scan + Forensic Formula Auditor (Python)

Always inspect **untrusted `.xlsx`/`.xlsm` uploads** via `zipfile` + `defusedxml` BEFORE handing them to Excel or heavy parsers (blocks XXE, entity-expansion "billion laughs" bombs, and zip-bombs!).

```python
import re
import zipfile
from pathlib import Path
from collections import defaultdict
import defusedxml.ElementTree as DET
import openpyxl

ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#SPILL!", "#CALC!")
VOLATILE_RE = re.compile(r"\b(INDIRECT|OFFSET|RAND|RANDBETWEEN|TODAY|NOW|CELL|INFO)\s*\(", re.I)
# Constants embedded inside arithmetic (ignore simple 0, 1, 2, 100, 12, 360, 365, -1)
CONST_RE = re.compile(r"(?<![A-Za-z0-9_\"$!])(\d+(?:\.\d+)?)(?![A-Za-z0-9_\"%])")
ALLOWED_CONSTS = {"0", "1", "2", "10", "12", "100", "360", "365", "366", "24", "60"}
TEXT_NUM_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^-?\d+\.\d+$")

def safe_ooxml_prescan(xlsx_path: str, max_uncompressed_mb: int = 200) -> dict:
    """Validate ZIP structure, detect VBA macros, external links, and parse XML safely with defusedxml."""
    p = Path(xlsx_path)
    findings = {"has_vba": False, "external_links": 0, "xml_files": 0, "total_mb": 0.0}
    with zipfile.ZipFile(p, "r") as zf:
        total = sum(info.file_size for info in zf.infolist())
        findings["total_mb"] = round(total / (1024 * 1024), 2)
        if findings["total_mb"] > max_uncompressed_mb:
            raise ValueError(f"Zip-bomb guard triggered: {findings['total_mb']} MB > {max_uncompressed_mb} MB")
        for name in zf.namelist():
            if name.lower().endswith("vbaproject.bin"):
                findings["has_vba"] = True
            if name.startswith("xl/externalLinks/"):
                findings["external_links"] += 1
            if name.endswith(".xml") or name.endswith(".rels"):
                DET.fromstring(zf.read(name))  # raises on XXE / DTD / entity bombs!
                findings["xml_files"] += 1
    return findings

def normalize_formula_shape(formula: str) -> str:
    """Rough relative-pattern check across a row: replaces column letters/row numbers with tokens."""
    return re.sub(r"\$?[A-Z]+\$?\d+", "CELL", formula.upper())

def audit_workbook(xlsx_path: str) -> dict:
    """Read-only forensic audit of formulas, cached values, hidden tabs, overrides, and text-numbers."""
    ooxml = safe_ooxml_prescan(xlsx_path)
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False, keep_vba=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True, keep_vba=False)

    report = {
        "ooxml": ooxml,
        "hidden_sheets": [],
        "broken_names": [],
        "errors": [],
        "buried_hardcodes": [],
        "row_inconsistencies": [],
        "text_numbers": [],
        "volatile_counts": defaultdict(int),
        "none_formula_caches": 0,
    }

    for dn in wb_f.defined_names.values():
        if dn.attr_text and "#REF!" in str(dn.attr_text):
            report["broken_names"].append(f"{dn.name} -> {dn.attr_text}")

    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        if ws_f.sheet_state != "visible":
            report["hidden_sheets"].append(f"{sname} ({ws_f.sheet_state})")

        for r in range(1, ws_f.max_row + 1):
            row_shapes = {}
            for c in range(1, ws_f.max_column + 1):
                cf = ws_f.cell(r, c)
                cv = ws_v.cell(r, c)
                val_f, val_v = cf.value, cv.value

                # 1. Error scan (both formulas & cached values)
                for candidate in (val_f, val_v):
                    if isinstance(candidate, str) and any(tok in candidate for tok in ERROR_TOKENS):
                        report["errors"].append(f"{sname}!{cf.coordinate}={candidate}")

                # 2. Formula checks
                if isinstance(val_f, str) and val_f.startswith("="):
                    if val_v is None:
                        report["none_formula_caches"] += 1
                    if VOLATILE_RE.search(val_f):
                        report["volatile_counts"][sname] += 1
                    # Strip quoted strings before scanning for buried numeric constants
                    stripped = re.sub(r'"[^"]*"', "", val_f)
                    nums = [n for n in CONST_RE.findall(stripped) if n not in ALLOWED_CONSTS]
                    if nums:
                        report["buried_hardcodes"].append(f"{sname}!{cf.coordinate}: {val_f} (consts={nums})")
                    row_shapes[c] = ("F", normalize_formula_shape(val_f))
                elif isinstance(val_f, (int, float)):
                    row_shapes[c] = ("N", "NUM")
                elif isinstance(val_f, str) and TEXT_NUM_RE.match(val_f.strip()):
                    report["text_numbers"].append(f"{sname}!{cf.coordinate}='{val_f}'")

            # 3. Row consistency: detect hardcoded number dropped inside a horizontal formula block
            formula_cols = [col for col, (t, _) in row_shapes.items() if t == "F"]
            if len(formula_cols) >= 3:
                c_min, c_max = min(formula_cols), max(formula_cols)
                shapes_set = {row_shapes[col][1] for col in formula_cols}
                mid_nums = [col for col in range(c_min, c_max + 1) if row_shapes.get(col, ("", ""))[0] == "N"]
                if mid_nums or len(shapes_set) > 1:
                    report["row_inconsistencies"].append(
                        f"{sname}!Row {r}: shapes={len(shapes_set)}, inline_hardcodes_cols={mid_nums}"
                    )

    wb_f.close()
    wb_v.close()
    return report
```

*Note:* Run `safe_ooxml_prescan` first — never feed unverified zip archives directly to COM or VBA!

---

## 4. Headless Recalculation: LibreOffice `recalc.py` vs Windows Excel COM

**Problem:** `openpyxl` writes formulas with `cached value = None`. Audit tools reading `data_only=True` see blanks unless recalculated!

### Option A: Linux / macOS / CI — LibreOffice Headless
```bash
# Always write to a COPY folder so original is untouched!
libreoffice --headless --convert-to xlsx --outdir /tmp/recalc_out ./model.xlsx
```
*(Caveat: LibreOffice does NOT evaluate Excel-exclusive M365 functions like `STOCKHISTORY`, `=PY()`, `=COPILOT()`, Power Query, or DAX Data Model measures, and some dynamic array formulas need `_xlfn.` verification!)*

### Option B: Windows — Microsoft Excel COM (100% Native Fidelity)
Wrap `win32com.client` (or `xlwings`) strictly inside `try ... finally` with `AutomationSecurity = 3` (`msoAutomationSecurityForceDisable` — **NEVER run macros while auditing!**):
```python
import win32com.client as win32

def com_recalc_copy(src_xlsx: str, out_xlsx: str) -> None:
    excel = win32.DispatchEx("Excel.Application")
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable!
        wb = excel.Workbooks.Open(src_xlsx, UpdateLinks=0, ReadOnly=True)
        try:
            excel.CalculateFullRebuild()
            wb.SaveCopyAs(out_xlsx)
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
```
*(Check Task Manager / `Get-Process EXCEL` returns zero orphaned instances!)*

---

## 5. Forensic Audit Report Template (Deliverable Format)
```markdown
## Audit Summary: `<WorkbookName>` (Scope: `<Selection | Sheet | Full Model>`)
- **OOXML Safety:** `<XX>` XML files parsed via `defusedxml`, `<MB>` uncompressed, VBA=`<Yes/No>`, External Links=`<N>`.
- **Recalc Engine:** `<Excel COM 16.x (macros disabled) / LibreOffice X.X>` — Uncached formulas: `<0>`.
- **Overall Verdict:** `PASS` / `PASS WITH WARNINGS` / `FAIL (Do Not Rely)`

| Severity | Count | Sheet / Cell | Finding | Recommended Fix |
| :--- | :---: | :--- | :--- | :--- |
| CRITICAL | 0 | — | Formula errors (`#REF!`, `#DIV/0!`, etc.) | — |
| CRITICAL | 1 | `04_3Stmt!F18` | Buried hardcode `=SUM(F12:F17)+50000` | Move `50000` to blue `01_Inputs` row |
| HIGH | 1 | `Archive_Old` | `veryHidden` tab linked by `00_Cover!D4` | Unhide/verify or archive cleanly |
```

---

## 6. Empirical Research Benchmarks & Famous Failure Controls (`v1.6`)

*Anchored to **Panko** field audits, **Powell, Baker & Lawson** (*Decision Support Systems*, 2008), **EuSpRIG**, and **ICAEW Twenty Principles** — full dossier: [`docs/research/excel-gsheets-studies-and-oss-projects.md`](../../../docs/research/excel-gsheets-studies-and-oss-projects.md).*

- **Why Auditing Is Mandatory (Not Optional):**
  - `~94%` of audited operational spreadsheets contain errors (*Panko* field audits).
  - Empirical formula-cell error rate (CER): **`0.9%–1.8%`** under rigorous *Powell, Baker & Lawson* audits (`~5.2%` early aggregate estimate) — **on a 5,000-formula sheet, that is `45–90` hidden defects!**
- **4 Mandatory Anti-Disaster Gates (Derived from EuSpRIG Horror Stories):**
  1. **JPMorgan "London Whale" (`$6.2B+`, 2012):** *Zero manual cross-file copy-paste* + independent reasonableness check on every volatility/risk/ratio divisor (`SUM` vs `AVERAGE` bug!).
  2. **Reinhart & Rogoff (2010/2013):** *Zero static partial row ranges* inside aggregations — enforce **Excel Tables (`Ctrl+T`)** (`tbl[Col]`) so omitted rows can never silently flip signs (`+2.2%` vs `-0.1%`).
  3. **Public Health England COVID-19 (`~16,000` lost rows, 2020):** **HARD BAN on legacy `.xls` (`65,536`-row silent truncation!)** — always `.xlsx`/`.xlsm` + assert `RowCount_Loaded == RowCount_Source`!
  4. **MI5 (2005):** Primary-key & length checksum validation + `sys_AuditLog` sign-off before any external export/email/webhook!
- **ICAEW Twenty Principles Core 8-Check Audit Sign-Off:**
  - [ ] `About / Home` documentation tab present (P7)
  - [ ] Data, Calculations, and Presentation separated onto distinct layers (P10)
  - [ ] Zero hardcoded constants buried inside formula expressions (P12)
  - [ ] Consistent drag-formulas across every row/column (zero mid-row overrides!)
  - [ ] Zero `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, `#CALC!` after `CalculateFullRebuild`
  - [ ] Zero legacy `.xls` / external broken `[Book1.xlsx]` links
  - [ ] `Checks` roll-up tab shows `ALL PASS / BALANCED (0.00)`
  - [ ] Formula/system cells protected + version & backup dated (P14–P20)
