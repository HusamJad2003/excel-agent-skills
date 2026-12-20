---
name: excel-studio-orchestrator
description: Master Excel creative brief, multilingual intake, and 22-skill router with Swarm support.
---

# Excel Studio Orchestrator

Intake, architecture direction, and routing hub for all **22 specialist Excel skills** (`excel-agent-skills`).

> **Protocols:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md) · [`PORTABLE_SWARM_PROTOCOL.md`](../../docs/guides/PORTABLE_SWARM_PROTOCOL.md) · Mandatory manual: [`Excel_Agent_Skills_Complete_Guide_EN.pdf`](../../docs/Excel_Agent_Skills_Complete_Guide_EN.pdf)

## When to Use
- Multi-domain workbooks, Company Interface apps, or scratch builds needing unified UI, macro, formula, and script rules.
- Single-agent **Mode B** sequential 5-role Swarm (`<150`-token handoffs) or `-Lean` installs (`./specialists/`).

## Multi-Skill Route (1 -> 22 Across 5 Domains)
- **D1 UI & Core (5):** `company-interface-app-shell` -> `spreadsheet-design-and-themes` -> `forms-data-entry-and-validation` (+ `ribbon-buttons-and-shortcuts`, `printing-pdf-and-page-setup`).
- **D2 Macros & VBA (4):** `macro-recorder-and-no-code-automation` -> `vba-core-and-error-handling` -> `vba-userforms-and-crud-apps` (+ `office-scripts-and-power-automate`).
- **D3 Data & Stats (4):** `data-cleaning-and-tables` -> `formulas-dynamic-arrays-and-lambda` -> `power-query-etl-and-m-code` (+ `statistics-and-megastat-addin`).
- **D4 BI & Micro-UX (3):** `pivot-tables-data-model-and-dax` -> `charts-visuals-and-mckinsey-graphics` -> `interactive-dashboards-and-micro-ux`.
- **D5 Apps, Finance, Sheets & AI (6):** `accounting-inventory-pos-and-hr-apps` · `erp-odoo-zoho-migration-and-bridge` · `financial-modeling-and-valuation` · `google-sheets-and-apps-script` · `ai-copilot-python-and-openpyxl` · `audit-and-mcp-workbook-control`.

## Core Locks & Guards
- **2-round max intake** (or Fast-Track): lock runtime, HEX tokens, fonts, locale (`,`/`;`, `A4`/`Letter`), RTL, and outputs once.
- **Craft floor:** `Data`/`Calc`/`UI`/`Archive` · `Ctrl+T` · WCAG `>= 4.5:1` · zero `All Borders` or `###`.
- **Script safety:** Canonical EN formulas in code, `ChrW`/`tbl_i18n` in VBA, `DisplayRightToLeft = True` for RTL.
- **Verify:** Zero `#REF!`/`#NAME?`/`#SPILL!`, COM PDF/PNG check (`try/finally`), UI restore on close.

## References
- [master-intake-and-routing-matrix.md](./references/master-intake-and-routing-matrix.md) — Intake, presets, brief & 23-skill router.
- [global-locale-rtl-and-separator-matrix.md](./references/global-locale-rtl-and-separator-matrix.md) — Fonts, `,`/`;`, `A4`/`Letter` & VBA Unicode.
