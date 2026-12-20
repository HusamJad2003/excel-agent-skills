---
name: excel-statistics-and-megastat-addin
description: MegaStat.xlam setup, STAT 110, Analysis ToolPak, t-tests, ANOVA, regression, p-value, Solver.
---

# Excel Statistics, MegaStat Add-in & Solver

`STAT 110` statistics covering permanent `MegaStat.xlam` install, Windows `Unblock`, Arabic/LTR fixes, `Analysis ToolPak`, hypothesis tests, `p-value`, and `Solver`.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Installing, unblocking, enabling, or fixing **`MegaStat.xlam`** (Win/Mac, bilingual AR/EN Excel).
- `Analysis ToolPak` (`Data > Data Analysis`), Descriptive, Frequency, CIs, *t*-tests, Chi-Square, ANOVA, Regression, `p-value`.
- What-If optimization: **`Goal Seek`**, **`Scenario Manager`**, **`Solver`**.

## Hard Engineering & Multilingual Guards
- **ALWAYS:** Extract `MegaStat.xlam` to a **permanent folder** (not `Temp`), check Windows **`Unblock`**, click **`Enable Macros`** (`تمكين وحدات الماكرو`), switch **both** Display Language (`English`) AND `Default direction` (`Left-to-right`) with full restarts! Report effect size alongside `p-value` (evidence vs `H0`).
- **NEVER:** Click `Disable Macros`, say "accept `H0`" or "`p` = prob `H0` is true", confuse `STDEV.S`/`.P`, or fabricate unindexed video citations.
- **Verify:** `Data > MegaStat` visible, col `A` on left, `n`/`df`, and `Solver` binding constraints.

## Full Reference
- [megastat-install-bilingual-and-toolpak.md](./references/megastat-install-bilingual-and-toolpak.md)
- [statistical-tests-interpretation-and-solver.md](./references/statistical-tests-interpretation-and-solver.md)
