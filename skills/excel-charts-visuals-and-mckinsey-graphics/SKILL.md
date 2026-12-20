---
name: excel-charts-visuals-and-mckinsey-graphics
description: Excel McKinsey radial bar, donut KPI, waterfall, bullet, gauge, Gantt, heatmap, sparklines.
---

# Excel Charts, Visuals & McKinsey Graphics

Consulting-grade native visuals: McKinsey Radial Bars, KPI Donuts, Waterfalls, Bullet/Speedometer Gauges, Gantt, Heatmaps, Sparklines, Progress Bars, and KPI Hero Cards.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Core charts (`Alt+F1`), dynamic titles (`=CellRef`), `.crtx` templates, **Okabe-Ito** series.
- **McKinsey Radial Bar** (`100-Value` helper), **KPI Donut** (`70%` hole), **Waterfall** (Pivot workaround), **Bullet**, **Speedometer**, **Gantt**, **Heatmap**, **Sparklines**, `100% Stacked Progress Bar`.

## Hard Engineering & Multilingual Guards
- **ALWAYS:** Include `=100 - [Original %]` (`No Fill`) on McKinsey Doughnuts; run **`Switch Row/Column`** + `Gap Width: 0%` on `100% Stacked Bar` trackers; use `Align > Snap to Grid`; apply **Okabe-Ito** / Gray+1-Accent colorblind-safe series; **`Save as Template`**.
- **NEVER:** Omit the `100 - Value` helper (stretches rings to 100%), convert a **PivotChart** directly to **Waterfall** (unsupported!), leave gridlines on KPI cards, skip `Values in reverse order` for **RTL**, **or leave category axis labels at `y=0` colliding with negative bars** (set `Axes(xlCategory).TickLabelPosition = xlLow` `-4134` whenever any value `< 0`!).
- **Verify:** Zero-baseline bars, zero overlapping labels/legends, clean single-language legend text (no `Cash / كاش` slash clutter), Doughnut `holeSize 38–50%` (smaller hole for compact dashboard cards so percentages sit squarely inside wedges), `>= 4.5:1` contrast, print-clean alignment.

## Full Reference
- [mckinsey-radial-donut-waterfall-and-bullet.md](./references/mckinsey-radial-donut-waterfall-and-bullet.md)
- [gantt-heatmap-sparklines-progress-and-kpi-cards.md](./references/gantt-heatmap-sparklines-progress-and-kpi-cards.md)
