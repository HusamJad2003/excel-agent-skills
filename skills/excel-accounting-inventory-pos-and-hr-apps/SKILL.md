---
name: excel-accounting-inventory-pos-and-hr-apps
description: Excel Accounting, COA, Double-Entry, VAT, Inventory, POS, Payroll, HR, and CMMS apps.
---

# Excel Accounting, Inventory, POS & HR Apps

Business workbook blueprints from **1,001 Accounting videos**, **120 local MP4s**, and top Excel app patterns.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- COA, Double-Entry Journals, Trial Balance, IS/BS/Cash Flow, Bank Reconciliation, or VAT/E-Invoice prep.
- Inventory (`FIFO`/`WAC`, batch/expiry, reorder), POS billing/receipts, HR/Payroll, or Maintenance CMMS.

## Hard Engineering & Multilingual Guards
- **ALWAYS** separate raw `Ctrl+T` ledgers from views, enforce `ROUND(SUM(Debit)-SUM(Credit),2)=0`, compute `Available = Opening + In - Out`, and store Codes/SKUs/Barcodes/Tax IDs as Text (`@`).
- **ALWAYS** round currency/tax lines (`ROUND(...,2)` or `3`), mirror `DisplayRightToLeft` + `A4`/Unicode labels for Arabic RTL.
- **NEVER** hardcode totals, delete posted journal rows (reverse instead), or mix drafts into Trial Balance/VAT.
- **Verify:** Zero `#REF!`/`#DIV/0!`/`#VALUE!`/`#NAME?`, `A = L + E`, cash ties to Bank Recon, 1-page clean print.

## Full Reference
- [accounting-statements-bank-vat.md](./references/accounting-statements-bank-vat.md) — COA, journal, TB, IS/BS/CF, bank recon, VAT/E-Invoice & close checklist.
- [inventory-pos-payroll-cmms-apps.md](./references/inventory-pos-payroll-cmms-apps.md) — Stock, FIFO/WAC, FEFO expiry, POS, payroll/HR & CMMS blueprints.
- **Full Corporate GL / TB / Tax:** See [`excel-corporate-accounting-and-gl`](../excel-corporate-accounting-and-gl/SKILL.md) for 3-stage Trial Balance, AR/AP aging, Fixed Assets, ZATCA/ETA/EU VAT & EOSB accruals.
