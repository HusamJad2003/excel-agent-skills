---
name: excel-google-sheets-and-apps-script
description: Google Sheets QUERY, IMPORTRANGE, ARRAYFORMULA, AppSheet, Apps Script, n8n, Excel parity.
---

# Google Sheets & Apps Script Automation

Cloud spreadsheet craft from **1,358 Google Sheets videos** (**440 Apps Script**): `QUERY`, `IMPORTRANGE`, `ARRAYFORMULA`, `AppSheet`, Apps Script, and `n8n` bridges.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Live Sheets systems using `QUERY`, `IMPORTRANGE`, `ARRAYFORMULA`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `SPARKLINE`, or `AppSheet`.
- Apps Script menus, triggers, HTML RTL sidebars, Gmail/PDF dispatch, `n8n` webhooks, or Excel ↔ Sheets migration.

## Hard Engineering & Multilingual Guards
- **ALWAYS** batch `getValues()`/`setValues()`, guard concurrent writes with `LockService`, and store secrets in `PropertiesService.getScriptProperties()`.
- **ALWAYS** use `Col1`/`Col2` on computed `{...}`/`IMPORTRANGE` inside `QUERY()`, align **Locale** (`,` vs `;` + dates), and enable **Sheet direction → Right-to-left** for Arabic/Hebrew tabs.
- **NEVER** hardcode tokens in cells/HTML, put `MailApp`/`UrlFetchApp` inside simple `onEdit` (use installable triggers), or expect `.xlsm` VBA to run in Sheets.
- **Verify:** `#REF!` links authorized, zero `#ERROR!` parse fails, `< 6 min` runtime, clean RTL PDF/email output.

## Full Reference
- [sheets-formulas-and-appsheet.md](./references/sheets-formulas-and-appsheet.md) — Power formulas, `AppSheet`, RTL/locale & Excel parity table.
- [apps-script-automation-and-n8n.md](./references/apps-script-automation-and-n8n.md) — Menus, triggers, `LockService`, PDF/Gmail, RTL sidebar & `n8n` webhooks.
