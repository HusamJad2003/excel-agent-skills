---
name: excel-office-scripts-and-power-automate
description: Zero-macro Office Scripts TypeScript, Automate tab, Power Automate flows, VBA migration.
---

# Excel Office Scripts & Power Automate

Zero-macro cloud automation: **`Automate` TypeScript (`ExcelScript`)** and **Power Automate** scheduled, email & SharePoint flows for **Excel for the Web** and macro-blocked teams.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Replacing `.xlsm` formatting or table pipelines where IT blocks VBA or teams use Excel for the Web.
- Accepting/returning JSON payloads from `main(workbook: ExcelScript.Workbook)` in Power Automate.

## Hard Engineering & Multilingual Guards
- **ALWAYS** verify the **`Automate` tab** is enabled by IT before choosing Office Scripts.
- **ALWAYS** target named **Excel Tables** (`getTable`), return plain **JSON-serializable** objects, and pass **ISO-8601 (`YYYY-MM-DD`)** dates (converting serials explicitly).
- **Multilingual / RTL:** Native UTF-8 strings; avoid `parseFloat` on locale comma-decimal text.
- **NEVER** attempt UserForms, local files, COM (`Outlook`/`PowerPoint`), or `onOpen` events in Office Scripts.
- **Verify:** Empty table, 10x rows, idempotent re-run, Web parity; AI/Copilot lives in `excel-ai-copilot-python-and-openpyxl`.

## Full Reference
- [office-scripts-typescript-and-tables.md](./references/office-scripts-typescript-and-tables.md) — `Record Actions`, TypeScript templates, Tables, JSON I/O & limits.
- [power-automate-flows-and-vba-migration.md](./references/power-automate-flows-and-vba-migration.md) — Scheduled/email/SharePoint/Forms flows & **VBA vs Office Scripts** matrix.
