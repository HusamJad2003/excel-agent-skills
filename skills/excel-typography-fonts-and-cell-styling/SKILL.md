---
name: excel-typography-fonts-and-cell-styling
description: Excel font pairings, LTR/RTL/CJK scales, ###-safe sizing, borders, cell styles, number formats.
---

# Excel Typography, Fonts & Cell Visual Craft

Precision typographic control for Excel workbooks: **script-safe font pairings**, **modular type scales**, **`###`-free column widths & row heights**, **restraint borders**, **Cell Styles**, and **4-section custom number formats**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Standardizing messy mixed fonts (`Calibri` + `Times` + `Comic`) into one clean executive typographic system.
- Fixing clipped Arabic/CJK/Indic rows, `###` overflows, crowded wrapped headers, ugly `All Borders`, or inconsistent number alignment.

## Hard Engineering & Script Guards
- **ALWAYS** limit workbooks to **1 primary font family** (plus optional `Consolas` for codes/formulas), size columns **`+2–5` chars (`+18%` numeric)**, and give Arabic/CJK/Indic rows **`+20–30%` height buffer**.
- **ALWAYS** right-align numbers, left-align LTR prose (right-align Arabic), center short codes/badges, and set `readingOrder=1` on SKUs/IBANs/phones inside RTL sheets.
- **NEVER** use `All Borders`, `Merge & Center` inside `Ctrl+T` tables, vertical rotated prose headers, or default `Shrink to Fit` that makes text microscopic.
- **Verify:** `Ctrl + P` PDF render check — zero `###`, zero clipped Arabic descenders/tashkeel, crisp column gutters, and consistent tabular digits.

## Full Reference
- [font-pairings-rtl-cjk-and-scales.md](./references/font-pairings-rtl-cjk-and-scales.md) — Cross-platform font matrix, modular pt scale, row heights, BiDi & PDF embedding.
- [borders-number-formats-and-cell-styles.md](./references/borders-number-formats-and-cell-styles.md) — Border hierarchy, custom Cell Styles, 4-section number formats & whitespace gutters.
