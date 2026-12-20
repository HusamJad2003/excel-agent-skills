---
name: excel-printing-pdf-and-page-setup
description: Excel 1-page print area, scaling, Print Titles, sheet ungrouping, A4/Letter, and batch PDF export.
---

# Excel Printing, PDF Export & Page Setup

Eliminate split printouts and export crisp **PDFs**: Print Area, `Fit All Columns` vs `Fit Sheet`, `Print Titles`, `Ctrl+Click` + Ungroup, `A4`/`Letter`, and batch PDF.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md) · [`modExportPDF.bas`](../../templates/vba_modules/modExportPDF.bas)

## When to Use
- Cut-off wide tables, tiny corner tables, multi-sheet prints, repeating headers, grayscale, or batch invoice PDFs.

## Hard Engineering & Multilingual Guards
- **ALWAYS** check `Ctrl+P` scale `%`, use **`Fit All Columns`** for long tables (`Fit Sheet` ONLY for 1-page briefs), and set **`Print Titles`**.
- **ALWAYS** set **`A4`** (global) vs **`Letter`** (US/CA), mirror RTL headers/footers, and **ungroup** `Ctrl+Click` tabs immediately!
- **NEVER** leave `No Scaling` on wide sheets, copy tables just to print (`Print Selection`), or hardcode `https://` OneDrive paths in VBA.
- **Verify:** `Create PDF/XPS` (or COM), zero `###`, clipped cols, or broken Arabic shaping.

## Full Reference
- [page-setup-scaling-and-multisheet-printing.md](./references/page-setup-scaling-and-multisheet-printing.md) — Scaling, Ahmed Sobhy stretching, `Ctrl+Click`, `A4`/`Letter`, ink-saving & RTL headers.
- [batch-pdf-export-and-vba-automation.md](./references/batch-pdf-export-and-vba-automation.md) — Fast VBA PDF loops, `openpyxl` `fitToPage` trap & COM visual QA.
