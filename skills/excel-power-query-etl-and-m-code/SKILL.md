---
name: excel-power-query-etl-and-m-code
description: Excel Power Query ETL, From Folder CSV/XLSX/PDF/Web, M functions, Query Folding, Data Model load.
---

# Excel Power Query ETL & M Code

Repeatable `C1 -> C2 -> C3` ETL in Excel Power Query (`Data > Get Data`) and case-sensitive **M**, scaling past `1,048,576` rows via the Data Model.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Recurring cleanup; `From Folder` (`CSV`/`XLSX`/`PDF`/`Web`/`Access`/`SAP`).
- `Unpivot`, `Merge` (6 joins, 2D keys), `Append`, custom M functions, `Drill Down` params.
- Loading `>1,048,576` (`3M+`) rows via **`Only Create Connection` + `Add to Data Model`**.

## Hard Engineering & Multilingual Guards
- **ALWAYS:** Click **`Transform Data`** (never raw `Load`), enable `Formula Bar` + profiling views, exclude `~$*` temp/hidden files, set **`Encoding=65001`** (UTF-8) for Arabic/CJK CSVs, prefer **`Reference`** over `Duplicate`, order `Conditional Column` strictly, load Pivot-only queries directly to `PivotTable Report`.
- **NEVER:** Dump `>1M` rows onto a grid, ignore **M case-sensitivity**, mix unrelated files in `Combine` folders, or break Query Folding before filtering.
- **Verify:** `Unique` vs `Distinct`, `View Native Query`, column types, and `Data > Refresh All`.

## Full Reference
- [sources-profiling-cleaning-and-reshaping.md](./references/sources-profiling-cleaning-and-reshaping.md)
- [merges-m-functions-folding-and-data-model.md](./references/merges-m-functions-folding-and-data-model.md)
