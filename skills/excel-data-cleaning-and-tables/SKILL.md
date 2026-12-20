---
name: excel-data-cleaning-and-tables
description: Excel Ctrl+T Tables, TRIM, CHAR(160), Arabic normalization, Flash Fill, blanks fill-down, auditing.
---

# Excel Data Cleaning & Tables

Turns messy exports into structured `Ctrl+T` Excel Tables with clean types, Arabic/Unicode normalization, fast keyboard cleaning, and zero errors.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Official `Ctrl+T` Excel Tables with auto-expanding structured refs.
- One-time cleaning: `TRIM`/`CLEAN`/`CHAR(160)`, Arabic Alef/Ya/Tatweel normalization, `Flash Fill`, `Text to Columns`, `Remove Duplicates`, `Blanks` fill-down.
- Text-to-date/number rescue, `E+` long-ID protection (desktop/mobile), error auditing.
- *(Recurring/multi-file dumps → `excel-power-query-etl-and-m-code`.)*

## Hard Engineering & Multilingual Guards
- **ALWAYS:** `Autofit` first; Row 1 headers, zero merged cells/blank rows above; insert right blank column before `Text to Columns`; format `14+`-digit IDs as **`Text`** first; normalize Arabic in a **helper key column** only (keep display text intact!).
- **NEVER:** Clean monthly dumps manually, apply `All Borders`, leave merged cells inside Tables, or skip pasting values after `Blanks` fill-down.
- **Verify:** Zero Errors (`Go To Special > Errors`), `ISNUMBER`, unique keys, Mobile tab copy first.

## Full Reference
- [tables-structured-refs-and-cleaning-pipeline.md](./references/tables-structured-refs-and-cleaning-pipeline.md)
- [text-arabic-normalization-and-error-auditing.md](./references/text-arabic-normalization-and-error-auditing.md)
