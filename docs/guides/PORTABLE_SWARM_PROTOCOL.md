# Portable Swarm Protocol (Works With or Without `/swarm`)

Run studio-grade multi-role Excel, Company UI, VBA/Macro, BI, and ERP execution on **any AI tool** — whether it supports native parallel subagents (`/swarm`, Task tools, parallel agents) or runs in a **single-agent chat/CLI session** (ChatGPT, Codex, GitHub Copilot, standard Cursor, Gemini, Claude web/CLI).

> **Required Companion Manual:** Always keep [`docs/Excel_Agent_Skills_Complete_Guide_EN.pdf`](../Excel_Agent_Skills_Complete_Guide_EN.pdf) alongside installed skills as the canonical end-to-end human & agent guide (plus optional Arabic companion [`docs/Excel_Skills_Guide_AR.pdf`](../Excel_Skills_Guide_AR.pdf)).

---

## Mode A — Native Parallel Swarm (When `/swarm` or Subagents Exist)

Use true parallel workers whenever a build splits cleanly into **non-overlapping files** or benefits from **independent author vs. verifier contexts**:

1. **Strict File Ownership:** Assign every worker exclusive paths (never let two agents edit the same `.xlsx`, `.bas`, or `.py` file simultaneously).
2. **Recommended 4-Role Topology (Company Workbook / App Shell):**
   - `brief-architect` — Runs 2-round intake (or fast-track defaults), locks language/LTR/RTL, formula locale (`,` vs `;`), palette tokens, macro vs. no-macro mode, tab taxonomy, and skill route.
   - `workbook-builder` — Generates the `.xlsx` / `.xlsm` shell, Excel Tables (`Ctrl+T`), formulas, charts, Data Validation, `A4`/`Letter` print setup, or `openpyxl` build script.
   - `macro-and-data-engineer` — Writes pure-ASCII `.bas` VBA modules (`ChrW` / `Strings` table), Office Scripts (`.osts`), Power Query M scripts, or Odoo/Zoho UTF-8 CSV templates in separate files.
   - `qa-verifier` — Cold-eye independent check: Excel COM recalculation -> PDF -> PNG visual inspection, zero `#REF!`/`#DIV/0!`/`#NAME?`/`#SPILL!`/`###`, `Debits = Credits` check, RTL mirroring check, VBA `Option Explicit` & secret scan.
3. **Direct Peer Handoffs:** Tag only the next actor (`@qa-verifier`, `@workbook-builder`) on intermediate handoffs. Avoid CC'ing the coordinator on routine chatter.
4. **Independent Verification Gate:** Authors report build completion; `qa-verifier` logs `[HIGH]/[MED]/[LOW]` defects; authors fix in **one consolidated batch** and re-verify before delivery.

---

## Mode B — Sequential Role-Pass Swarm (Single-Agent Tools Without `/swarm`)

When the AI tool has **no native `/swarm` or subagent spawning**, emulate a disciplined 5-specialist swarm **sequentially inside one session**. Print the pass header, respect the role's sole scope, emit the compact handoff state block, and **switch mindsets cleanly** before starting the next pass:

| Pass | Role | Primary Scope & Exit Gate | Active Skills (Load On Demand) |
| :-: | :--- | :--- | :--- |
| **1** | **Solution Architect & Brief Lock** | Confirm objective, audience, language/script (LTR/RTL/CJK), list separator (`,`/`;`), paper size (`A4`/`Letter`), macro vs. no-macro mode, palette hexes, and 4-layer tab map. Exit: locked brief. | `excel-studio-orchestrator`, `excel-spreadsheet-design-and-themes` |
| **2** | **Data, Cleaning & Formula Engineer** | Design `Ctrl+T` Tables, clean inputs (`CHAR(160)`, Arabic normalization, dates), Power Query M / Star Schema / DAX / `XLOOKUP` / `FILTER` / `LAMBDA` / `GROUPBY`, accounting `BALANCED` checks. | `excel-data-cleaning-and-tables`, `excel-power-query-etl-and-m-code`, `excel-formulas-dynamic-arrays-and-lambda`, `excel-accounting-inventory-pos-and-hr-apps` |
| **3** | **Company UI & Visualization Designer** | Build 3-zone app shell (Sidebar LTR/RTL, KPI Hero Strip, Work Canvas), `gridlines=False`, WCAG contrast, McKinsey/Economist charts, borderless Slicers, `###`-free widths, 1-page Print Area. | `excel-company-interface-app-shell`, `excel-charts-visuals-and-mckinsey-graphics`, `excel-interactive-dashboards-and-micro-ux`, `excel-printing-pdf-and-page-setup` |
| **4** | **Automation, Macro & Integration Specialist** | Add Data Validation/forms, `.bas` VBA (`Option Explicit`, speed/error guard, `Variant` arrays, `ChrW`), flat UserForms, Office Scripts (`.osts`), Apps Script, ERP CSVs, or `openpyxl` generator. | `excel-forms-data-entry-and-validation`, `excel-vba-core-and-error-handling`, `excel-vba-userforms-and-crud-apps`, `excel-office-scripts-and-power-automate`, `excel-erp-odoo-zoho-migration-and-bridge` |
| **5** | **Independent QA Verifier** | **Cold-eye adversarial pass** — drop author bias, inspect recalculated workbook/PDF/code as a hostile auditor, report defects, run **one fix cycle**, then re-verify. | Verification gates in `UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md` |

### Compact 6-Line Handoff State Block (`< 150` est. tokens)

Emit this exact block at the end of Passes 1–4 instead of repeating earlier conversation history:

```text
[SWARM-STATE v1 | Pass: X/5 -> Next: <Role> | Lang: <bcp47> <LTR|RTL|CJK> | Mode: <XLSX|XLSM|GS|PY>]
Goal: <workbook/app type, tab count, paper A4|Letter, sep ,|;, 1-line outcome>
Tokens: BG #______ | Card #______ | Side #______ | Pri #______ | Font: <name>
Locks: <4-layer tabs | VBA/No-VBA | RTL mirror y/n | numerals | print fit>
Artifacts: <exact file paths, tab/table/module names changed this pass>
Open/Risk: <max 3 concrete items by ID, e.g. inv-###, vba-mac-dict, or none>
```

### Mandatory Pass 5 — Hard Self-Critique Protocol

Before declaring any deliverable complete in Mode B, execute these 3 hostile checks explicitly:

1. **Formula, Math & Structural Check:** Zero `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, or `###` overflow after real Excel recalculation? Are `tbl*` headers intact, Data Validation dropdowns pointing to live ranges, and accounting journals `ROUND(SUM(Debit)-SUM(Credit),2)=0` (`BALANCED`)?
2. **Visual, Print & Multilingual Check:** Visually inspect Excel COM -> PDF -> PNG renders when tools permit. Check `>= 4.5:1` contrast, `gridlines=False` on UI tabs, clipped chart labels, `A4`/`Letter` 1-page fit, `DisplayRightToLeft = True` + right-side sidebar on RTL tabs, intact BiDi tokens, and zero mojibake in UTF-8 CSVs or `.bas` code.
3. **Security, Macro & Anti-Slop Check:** Does every `.bas` have `Option Explicit`, speed/error restore in `CleanExit`, pure-ASCII syntax (no raw Arabic literals), OneDrive path guard, Win/Mac Dictionary guard, `xlSheetVeryHidden` escape hatch + no plaintext secrets, and **zero** neon-border dark clutter? Report `[HIGH]/[MED]/[LOW]` defects honestly, fix every `[HIGH]`/`[MED]` item in one pass, and re-verify before signing off.

---

## Lean Token Budget Rules (Both Modes)

- **Cap handoff state at `< 150` est. tokens.** Never paste full prior outputs or re-explain locked decisions.
- **Refer by ID and coordinate** (e.g., `Home!E4:G7`, `tblInventory[Status]`, `modCompanyUI.bas:L42`, `EX-011`) instead of quoting whole tables or modules.
- **Progressive skill loading:** Read only `1–3` active `SKILL.md` files + the specific `references/*.md` file needed for the current pass — never dump all 21 skills into context at once.
- **Shell/Python over chat:** Run `openpyxl` generators, CSV audits, and COM PDF exports via terminal scripts rather than pasting long source dumps into chat turns.
- **One fix round by default:** Batch all verifier defects into a single targeted repair pass to avoid wasteful micro-turn ping-pong.
