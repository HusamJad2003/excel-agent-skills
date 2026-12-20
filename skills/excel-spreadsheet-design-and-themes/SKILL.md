---
name: excel-spreadsheet-design-and-themes
description: Excel 3-tier color tokens, WCAG contrast, script-safe fonts, Data/Calc/UI layers, Ctrl+T hygiene.
---

# Excel Spreadsheet Design, Tokens & Theme Hygiene

**3-tier color tokens**, **60-30-10 balance**, **WCAG AA contrast**, **Okabe-Ito series**, **script-safe `###`-free sizing**, **`Data`/`Calc`/`UI`/`Archive`** layers, and **`Ctrl+T` hygiene**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Polishing raw grid dumps into branded executive, financial, or corporate templates.
- Defining reusable 12-slot Office Themes (`.thmx`), custom number formats, and Input vs Formula color coding.

## Hard Engineering & Multilingual Guards
- **ALWAYS** split `Data` (`Ctrl+T`), `Calc`, `UI`, and `Archive`/`Control`, style **Inputs** (`#EFF6FF` / blue font) vs **Formulas** (`#0F172A` / green cross-sheet links), and keep WCAG AA `>= 4.5:1` contrast.
- **ALWAYS** keep Row 1 single-row unmerged headers, pad column widths **`+2–5` chars** (`+18%` numeric) against `###`, use `Segoe UI`/`Arial` (Latin+AR) or `Noto Sans` (CJK/Indic), and bump CJK/Indic row heights `+25–30%`.
- **NEVER** apply `All Borders` (`Alt+H, B, A`), merge cells inside `Data` tables, or type 14+ digit IDs into `General` cells (`E+` corruption).
- **Verify:** Zero `###` in `Ctrl+P`, zero merged cells in `Data`, clean Mobile/iPad legibility, and colorblind-safe labels.

## Full Reference
- [color-tokens-wcag-and-theme-xml.md](./references/color-tokens-wcag-and-theme-xml.md) — Tokens, 60-30-10, 12-slot theme, WCAG/Okabe-Ito, 4-section custom formats, formula CF & Paste Special.
- [workbook-architecture-and-formatting-craft.md](./references/workbook-architecture-and-formatting-craft.md) — 4-layer model, Tiger 14 tips, `Ctrl+T` checklist, Split Screen & Mobile/iPad rules.
