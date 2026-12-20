---
name: excel-color-theory-and-palettes
description: Excel color systems, 60-30-10 balance, 10 brand palettes, WCAG AA, Okabe-Ito, and theme XML.
---

# Excel Color Theory, Palettes & Theme Engineering

Cohesive color architecture for Excel workbooks: **60-30-10 balance**, **10 industry HEX palettes**, **WCAG 2.2 AA contrast**, **Okabe-Ito chart series**, **12-slot `.thmx` theme XML**, and **print-safe conditional color scales**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Choosing or unifying workbook color palettes, brand themes (`theme1.xml`), or dark/light surface modes.
- Fixing rainbow spreadsheets, low-contrast KPI cards, unreadable Data Bars, or poor grayscale printouts.

## Hard Engineering & Accessibility Guards
- **ALWAYS** follow **60-30-10** (`60%` canvas, `30%` structural neutrals, `10%` focal + semantic accent) and keep **>= 4.5:1** WCAG AA text contrast (`>= 3:1` large KPIs).
- **ALWAYS** apply institutional finance color coding (**blue** inputs, **black** formulas, **green** cross-sheet links, **purple** external/API links) and pair Red/Green status with **text/icons (`▲/▼`, `OK/ERR`)**.
- **NEVER** use default Office rainbow bars, saturated neon fills behind dark text, or VBA `ColorIndex` instead of explicit `RGB(r,g,b)` / `Long`.
- **Verify:** Grayscale print preview (`Ctrl+P`), colorblind legibility, zero clashing conditional fills, and readable Data Bar labels.

## Full Reference
- [palettes-wcag-and-brand-themes.md](./references/palettes-wcag-and-brand-themes.md) — 10 HEX palettes, WCAG ratios, Okabe-Ito, finance colors & 12-slot `theme1.xml`.
- [conditional-color-scales-and-print-safe-inks.md](./references/conditional-color-scales-and-print-safe-inks.md) — Data Bars, heatmaps, icon sets, print-safe inks & VBA `RGB` helper.
