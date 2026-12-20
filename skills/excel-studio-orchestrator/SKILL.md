---
name: excel-studio-orchestrator
description: Master Excel company discovery gate, multilingual intake, and 27-skill router with Swarm.
---

# Excel Studio Orchestrator (v1.3)

Mandatory **Company Discovery Hard Gate** and router for all **27 specialists** (**28 total**, `excel-agent-skills`).

> **Protocols:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md) · [`PORTABLE_SWARM_PROTOCOL.md`](../../docs/guides/PORTABLE_SWARM_PROTOCOL.md) · [`Excel_Agent_Skills_Complete_Guide_EN.pdf`](../../docs/Excel_Agent_Skills_Complete_Guide_EN.pdf)

## When to Use
- New workbooks, Company Interface apps, accounting/GL, data-entry ops, alerts, styling, or multi-domain builds.
- Native `/swarm` 6-role builds, **Mode B** sequential handoffs (`<150` tok), or `-Lean` (`./specialists/`).

## STOP-and-Ask Company Discovery Hard Gate
- **STOP FIRST:** Never create files or call specialists until you ask the **10-Dimension Company Discovery Questionnaire** (in the user's language) and receive answers. Skip ONLY on *"use defaults"* / *"just build it"*.

## Multi-Skill Route (1 -> 27 Across 5 Domains)
- **D1 UI & Styling (7):** `company-interface-app-shell` -> `color-theory-and-palettes` -> `typography-fonts-and-cell-styling` -> `spreadsheet-design-and-themes` -> `forms-data-entry-and-validation` (+ `ribbon-buttons-and-shortcuts`, `printing-pdf-and-page-setup`).
- **D2 Macros & Alerts (5):** `macro-recorder-and-no-code-automation` -> `vba-core-and-error-handling` -> `vba-userforms-and-crud-apps` (+ `office-scripts-and-power-automate`, `alerts-notifications-and-reminders`).
- **D3 Data (4):** `data-cleaning-and-tables` -> `formulas-dynamic-arrays-and-lambda` -> `power-query-etl-and-m-code` (+ `statistics-and-megastat-addin`).
- **D4 BI (3):** `pivot-tables-data-model-and-dax` -> `charts-visuals-and-mckinsey-graphics` -> `interactive-dashboards-and-micro-ux`.
- **D5 Apps, GL & AI (8):** `corporate-accounting-and-gl` · `data-entry-operations-and-qa` · `accounting-inventory-pos-and-hr-apps` · `erp-odoo-zoho-migration-and-bridge` · `financial-modeling-and-valuation` · `google-sheets-and-apps-script` · `ai-copilot-python-and-openpyxl` · `audit-and-mcp-workbook-control`.

## Core Locks & Guards
- **Craft:** `Data`/`Calc`/`UI`/`Archive` · `Ctrl+T` · WCAG `>= 4.5:1` · zero `All Borders`/`###`.
- **Locale:** EN formulas in code, `ChrW`/`tbl_i18n` in VBA, `DisplayRightToLeft = True` for RTL, `A4`/`Letter`.
- **Verify:** Zero formula errors, `Dr=Cr`, COM PDF/PNG (`try/finally`), UI restore on close.

## References
- [master-intake-and-routing-matrix.md](./references/master-intake-and-routing-matrix.md) — 10-dim AR/EN interview, 8 sector presets & 28-skill router.
- [global-locale-rtl-and-separator-matrix.md](./references/global-locale-rtl-and-separator-matrix.md) — Fonts, `,`/`;`, `A4`/`Letter` & VBA Unicode.
