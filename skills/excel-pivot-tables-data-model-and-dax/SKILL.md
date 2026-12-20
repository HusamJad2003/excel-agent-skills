---
name: excel-pivot-tables-data-model-and-dax
description: Excel PivotTables, Calculated Items, Data Model Star Schema, DAX, borderless camouflaged Slicers.
---

# Excel PivotTables, Data Model & DAX

Interactive PivotTables, `Calculated Items`/`Fields`, Power Pivot Star Schemas, `DAX` measures, `CUBE` formulas, and borderless camouflaged Slicers/Timelines.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Summarizing large datasets via PivotTables, `Calculated Fields`/`Items`, and `PivotCharts`.
- Data Model Star Schema relationships, **DAX** (`CALCULATE`, `SUMX`, `RELATED`, Time Intelligence), `CUBEVALUE`.
- Camouflaged Slicers/Timelines synced via `Report Connections`.

## Hard Engineering & Multilingual Guards
- **ALWAYS:** Isolate PivotTables on `KPIs`/`Calculations` tabs; uncheck **`Generate GetPivotData`** and **`Autofit column widths on update`**; run `Field Buttons > Hide All`; **explicitly click** your custom duplicated Slicer style; use `1:*` **single-direction** `Dim → Fact` joins and a marked `Calendar` table.
- **NEVER:** Drag Pivot formulas with `GetPivotData` ON, leave gray field buttons on executive charts, link year slicers to full multi-year `Monthly Trend` charts, or use bare `/` instead of `DIVIDE`.
- **Verify:** Zero `Refresh All` errors, `Show Values As` checks, and RTL PivotTable mirroring.

## Full Reference
- [pivottables-calculated-items-and-slicers.md](./references/pivottables-calculated-items-and-slicers.md)
- [data-model-star-schema-and-dax.md](./references/data-model-star-schema-and-dax.md)
