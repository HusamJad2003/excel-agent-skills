---
name: excel-erp-odoo-zoho-migration-and-bridge
description: Excel bridge and migration for Odoo, Zoho, SAP, Onyx Pro, ERPNext, QuickBooks, and Xero.
---

# Excel ↔ ERP, Odoo, Zoho Migration & Bridge

Clean import/export schemas, **Arabic-safe UTF-8 CSV hygiene**, and reconciliation from **620 ERP + 1,573 Odoo + 1,458 Zoho videos** and **120 local MP4s**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Migrating **Excel ↔ Odoo / Zoho / SAP / Onyx Pro / ERPNext / QuickBooks / Xero** (COA, Contacts, Products/UoM, Opening Balances, Batch/Expiry, Invoices/Returns).
- Fixing Arabic mojibake, dropped leading zeros, date swaps, or deciding when to outgrow Excel.

## Hard Engineering & Multilingual Guards
- **ALWAYS** load in order: `COA → Tax/UoM → Warehouses → Contacts → Products/BOM → Opening GL/AR/AP/Stock`.
- **ALWAYS** format SKUs/Barcodes/IBANs/Tax IDs as Text (`@`), use ISO `YYYY-MM-DD`, decimal `.`, stable `External ID`s, and UTF-8 (`utf-8-sig` for Excel view; no-BOM `utf-8` for Odoo/ERPNext).
- **NEVER** post parent summary accounts, double-count AR/AP subledgers with lump-sum GL, or cut over without a Sandbox dry-run.
- **Verify:** Row counts match, Trial Balance & `3999` clearing equal `0.00`, AR/AP/Stock tie to cutover snapshot.

## Full Reference
- [erp-import-export-templates.md](./references/erp-import-export-templates.md) — Exact CSV schemas for Odoo, Zoho, SAP, Onyx Pro, ERPNext, QBO & Xero.
- [utf8-hygiene-reconciliation-and-scaling.md](./references/utf8-hygiene-reconciliation-and-scaling.md) — UTF-8 validator, cutover reconciliation & Excel-vs-ERP matrix.
