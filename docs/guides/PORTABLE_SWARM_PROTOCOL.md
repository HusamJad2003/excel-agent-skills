# Portable Swarm Protocol (`v1.3` — Native `/swarm` + Sequential Fallback)

Run studio-grade multi-role Excel, Company UI, Corporate Accounting, Data Entry QA, VBA/Macro, BI, and ERP execution on **any AI tool** — preferring **Native Parallel `/swarm`** when available, with a disciplined **Mode B** sequential fallback for single-agent chat/CLI sessions.

> **Required Companion Manual:** Keep [`docs/Excel_Agent_Skills_Complete_Guide_EN.pdf`](../Excel_Agent_Skills_Complete_Guide_EN.pdf) alongside installed skills (plus optional Arabic companion [`docs/Excel_Skills_Guide_AR.pdf`](../Excel_Skills_Guide_AR.pdf)).

---

## Mode A — Native Parallel `/swarm` 6-Role Team (First-Class Default)

When `/swarm` or parallel subagents exist, spawn **non-overlapping specialists** with exclusive file ownership — never let two agents edit the same `.xlsx`, `.bas`, `.md`, or `.py` file simultaneously:

| # | Swarm Role | Exclusive Scope & Skills Loaded | Primary Deliverable |
| :-: | :--- | :--- | :--- |
| **1** | `orchestrator` / `intake` | Runs **STOP-and-Ask 10-Dimension Company Discovery Hard Gate**, locks brief, currency/VAT/weekend, palette, RTL, runtime mode, and routes tasks (`excel-studio-orchestrator`) | Confirmed Company Brief + DAG assignments |
| **2** | `accounting` | Designs COA (`1xxx–5xxx`), Double-Entry Journal (`Dr=Cr`), GL, Trial Balance, P&L/BS/CF, VAT/e-invoice, AR/AP aging, Bank Rec, Fixed Assets, EOSB (`excel-corporate-accounting-and-gl`, `excel-accounting-inventory-pos-and-hr-apps`, `excel-financial-modeling-and-valuation`) | Verified accounting/finance tabs & checks |
| **3** | `data-entry` | Builds operator forms, cascading dropdowns, barcode scanner flows, append-only staging table, duplicate/anomaly queue, quarantine log, audit trail, ERP UTF-8 CSV bridge (`excel-forms-data-entry-and-validation`, `excel-data-entry-operations-and-qa`, `excel-erp-odoo-zoho-migration-and-bridge`) | Input-locked form, staging & QA pipeline |
| **4** | `ui-shell-vba` | Builds 5-zone Company Interface App Shell (LTR/RTL dark/light sidebar, KPI strip, kiosk toggle), palettes/typography, unified Alerts & Notifications, `customUI14.xml`, pure-ASCII `.bas` VBA (`ChrW`/`tbl_i18n`), UserForms, Office Scripts (`excel-company-interface-app-shell`, `excel-color-theory-and-palettes`, `excel-typography-fonts-and-cell-styling`, `excel-spreadsheet-design-and-themes`, `excel-vba-core-and-error-handling`, `excel-vba-userforms-and-crud-apps`, `excel-office-scripts-and-power-automate`, `excel-alerts-notifications-and-reminders`, `excel-printing-pdf-and-page-setup`) | Branded shell, alerts, `.bas`/`.osts`, print/PDF setup |
| **5** | `formulas-bi` | Cleans raw feeds, writes Power Query M / Star Schema DAX / `XLOOKUP`/`FILTER`/`LAMBDA`/`GROUPBY`, builds consulting charts, camouflaged Slicers, KPI Hero cards & micro-UX (`excel-data-cleaning-and-tables`, `excel-power-query-etl-and-m-code`, `excel-formulas-dynamic-arrays-and-lambda`, `excel-pivot-tables-data-model-and-dax`, `excel-charts-visuals-and-mckinsey-graphics`, `excel-interactive-dashboards-and-micro-ux`, `excel-statistics-and-megastat-addin`, `excel-google-sheets-and-apps-script`, `excel-ai-copilot-python-and-openpyxl`) | ETL, formulas, DAX, charts & dashboards |
| **6** | `qa-verifier` | **Independent cold-eye auditor** (`excel-audit-and-mcp-workbook-control`): Excel COM recalc -> PDF -> PNG visual check, `0` formula errors, `Dr=Cr` balance, `###`/RTL/contrast check, VBA `Option Explicit`/ASCII/restore check, secret/link scan | Pass/Fail report (`[HIGH]/[MED]/[LOW]`) |

### Swarm Handoff & Defect Rules
1. **Direct peer mentions only:** Tag only the next actor (`@qa-verifier`, `@ui-shell-vba`), never CC the coordinator on routine chatter.
2. **One consolidated fix batch:** `qa-verifier` logs all defects together; authors fix once; `qa-verifier` re-verifies before sign-off.
3. **Never ship unverified Excel COM output:** Always run `try/finally` Excel COM cleanup (`0` orphaned `EXCEL.EXE`).

---

## Mode B — Sequential Role-Pass Fallback (Single-Agent Tools Without `/swarm`)

When the tool has **no native `/swarm` or subagents**, execute these 5 roles sequentially in one session. Emit the compact handoff state block (`<150` est. tokens) between passes and switch mindsets cleanly:

| Pass | Role | Scope & Exit Gate |
| :-: | :--- | :--- |
| **1** | **Orchestrator / Intake** | **STOP-and-Ask** 10-dimension discovery -> lock brief, locale, VAT, runtime, tokens & 4-layer tab map. |
| **2** | **Accounting & Data Entry** | COA, `Dr=Cr` GL/TB/Statements, VAT/AR/AP/EOSB + operator form, append-only staging & QA exception queue. |
| **3** | **Formulas, ETL & BI** | `Ctrl+T` Tables, Power Query M, DAX, dynamic arrays, Okabe-Ito charts, Slicers, KPI Hero cards & micro-UX. |
| **4** | **UI Shell, VBA & Print** | LTR/RTL sidebar app shell, ASCII `.bas` (`Option Explicit`/`ChrW`/restore guard), Office Scripts, `A4`/`Letter` PDF setup. |
| **5** | **Independent QA Verifier** | Hostile audit of formulas (`0` errors, `Dr=Cr=0`), COM PDF/PNG visuals, RTL shaping, security & anti-slop rules; fix `[HIGH]`/`[MED]` once & re-verify. |

### Compact 6-Line Handoff State Block (`< 150` est. tokens)
```text
[SWARM-STATE v1.3 | Pass: X/5 -> Next: <Role> | Lang: <bcp47> <LTR|RTL|CJK> | Mode: <XLSX|XLSM|GS|PY>]
Goal: <company/sector, tabs, paper A4|Letter, sep ,|;, VAT, 1-line outcome>
Tokens: BG #______ | Card #______ | Side #______ | Pri #______ | Font: <name>
Locks: <4-layer tabs | VBA/No-VBA | RTL mirror y/n | numerals | print fit>
Artifacts: <exact file paths, tab/table/module names changed this pass>
Open/Risk: <max 3 items by ID, e.g. inv-###, gl-diff, vba-mac-dict, or none>
```

---

## Lean Token Budget Rules (Both Modes)
- **Progressive skill loading:** Read ONLY `1–3` active `SKILL.md` files + the exact `references/*.md` needed for the current role — never dump all **28 skills** into context at once.
- **Refer by ID/coordinate** (`Home!E4:G7`, `tblInventory[Status]`, `modCompanyUI.bas:L42`) instead of pasting whole tables or files.
- **Shell/Python over chat:** Run `openpyxl` generators, CSV checks, and COM PDF exports via scripts.
- **One fix round by default:** Batch defects into one clean repair pass before final verification.
