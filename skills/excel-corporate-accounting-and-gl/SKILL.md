---
name: excel-corporate-accounting-and-gl
description: Full COA, Double-Entry GL, Trial Balance, P&L, BS, CF, VAT, AR/AP, Fixed Assets, EOSB.
---

# Excel Corporate Accounting & General Ledger

Full corporate bookkeeping in Excel: `1xxx–5xxx` COA, Double-Entry GL, 3-stage Trial Balance, P&L/BS/CF, VAT/e-invoicing, AR/AP aging, Bank Recon, Fixed Assets, Payroll & EOSB accruals.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Corporate bookkeeping, monthly/year-end close, Unadjusted/Adjusted/Post-Closing Trial Balance, and P&L / BS / Indirect CF.
- ZATCA/ETA/EU VAT prep, AR/AP aging, Bank Recon, depreciation (`SLN`/`DDB`/`SYD`), or payroll & EOSB accruals.

## Hard Engineering & Multilingual Guards
- **ALWAYS** keep `tblJournal` append-only (`Posted` immutable), check `ROUND(SUM(Debit)-SUM(Credit),Dec)=0`, and format Account Codes, Tax IDs & IBANs as Text (`@`).
- **ALWAYS** set `DisplayRightToLeft = True` + bilingual EN/AR COA labels, `A4` print, and ISO `YYYY-MM-DD` dates for Arabic/MENA entities.
- **NEVER** delete posted entries (reverse instead), post to summary parent codes, or mix drafts into TB/VAT.
- **Verify:** Zero `#REF!`/`#DIV/0!`/`#VALUE!`/`#NAME?`/`#N/A`, `A = L + E`, CF ties to BS & Bank Recon, VAT ties to GL.

## Full Reference
- [coa-journal-trial-balance-and-statements.md](./references/coa-journal-trial-balance-and-statements.md) — `1xxx–5xxx` COA, GL, 3-stage TB, P&L/BS/CF & Month-End Close.
- [tax-vat-reconciliation-ar-ap-and-eosb.md](./references/tax-vat-reconciliation-ar-ap-and-eosb.md) — ZATCA/ETA/EU VAT, AR/AP aging, Bank Recon, Fixed Assets & EOSB.
