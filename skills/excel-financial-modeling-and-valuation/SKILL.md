---
name: excel-financial-modeling-and-valuation
description: DCF, WACC, LBO, 3-statement models, debt sweeps, sensitivity, SaaS ARR, Comps, CFO color.
---

# Excel Financial Modeling & Valuation

Institutional 3-statement, DCF, LBO, SaaS, and Comps modeling standards following Wall Street CFO conventions.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- 3-statement forecasts (IS/BS/CF), DCF (WACC + TV), LBO (Sources/Uses + debt sweep), or Trading Comps.
- SaaS ARR/MRR/NRR/Churn/Cohorts, 1D/2D sensitivity grids, or Sharia-compatible zero-interest models.

## Hard Engineering & Multilingual Guards
- **ALWAYS** isolate `01_Inputs`, enforce CFO 4-color coding (**Blue** input, **Black** formula, **Green** cross-sheet, **Red** external), and keep one formula per row across forecast years.
- **ALWAYS** gate circular debt/revolver interest with **`Circ_Switch` (`1`/`0`)**, declare scale/currency once (`$M`/`SAR '000`), and support *Murabaha/Ijara/Sukuk* profit rates where Sharia-compliant.
- **NEVER** bury constants in formulas, mix nominal cash flows with real WACC, or ship `g >= WACC`.
- **Verify:** Zero `#REF!`/`#DIV/0!`/`#VALUE!`/`#NAME?`/`#NUM!`, `BS Diff = 0.00` in every scenario, `Sources = Uses`, 1-page print.

## Full Reference
- [three-statement-dcf-and-lbo.md](./references/three-statement-dcf-and-lbo.md) — 3-statement links, `Circ_Switch`, DCF/WACC/TV, LBO sweep & Sharia note.
- [saas-comps-sensitivity-and-color-rules.md](./references/saas-comps-sensitivity-and-color-rules.md) — SaaS metrics, Comps, Data Tables & CFO 4-color checklist.
