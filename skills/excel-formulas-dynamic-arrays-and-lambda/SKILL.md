---
name: excel-formulas-dynamic-arrays-and-lambda
description: Excel 365 formulas, XLOOKUP, FILTER, GROUPBY, LET, LAMBDA, REGEX, financial, and spill debugging.
---

# Excel Formulas, Dynamic Arrays & LAMBDA

Modern Excel 365 formula engineering for lookups, dynamic arrays, `LET`/`LAMBDA`, `GROUPBY`/`PIVOTBY`, regex, finance, dates, and locale safety.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Lookups (`XLOOKUP`, `INDEX/MATCH`, `DGET`), `SUMIFS`/`COUNTIFS`/`SUMPRODUCT`.
- Dynamic arrays (`FILTER`, `UNIQUE`, `SORT`, `SORTBY`, `SEQUENCE`, `VSTACK`, `HSTACK`, `TOCOL`, `WRAPROWS`).
- `LET`, `LAMBDA`, `BYROW`/`BYCOL`, `GROUPBY`/`PIVOTBY`, `TEXTSPLIT`, `REGEX*`, `PMT`/`NPV`/`IRR`/`XIRR`, workdates.

## Hard Engineering & Multilingual Guards
- **ALWAYS:** Structured Table refs (`Table[Col]`), blue formula font, `LET` for repeated logic, `XLOOKUP`/`IFNA` fallback, `DGET` = **1 unique row** (`#NUM!` on dupes), match `,` vs `;` locale.
- **NEVER:** Hardcode tax/FX rates, nest 7+ `IF`s, use whole-column `SUMPRODUCT`, put spills inside `Ctrl+T` Tables, or ship `#SPILL!`/`#N/A`/`#REF!`/`#NAME?`.
- **Verify:** `Ctrl + ~`, `Evaluate Formula`, `ROUND(...,2)`, isolate LTR strings in BiDi.

## Full Reference
- [lookup-dynamic-arrays-and-groupby.md](./references/lookup-dynamic-arrays-and-groupby.md) — `XLOOKUP`, `INDEX/MATCH`, `VLOOKUP+CHOOSE/MATCH`, `OFFSET` vs `INDEX:INDEX`, Search Engine, `GROUPBY` fallback, 3D Refs, What-If/Solver.
- [lambda-text-regex-financial-and-dates.md](./references/lambda-text-regex-financial-and-dates.md)
