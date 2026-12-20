# Excel AI Agent Skills — Objective Ecosystem Comparison

An honest, grounded comparison between **`excel-agent-skills`** (this **21-skill** library) and notable public Excel skill repositories, CLI suites, and MCP servers on GitHub.

> **Verification Policy:** Descriptions below reflect **only** verified public repo scopes surfaced via live web search and local workspace audits — zero fabricated star counts, benchmark scores, or speculative feature claims. Full local + GitHub audit details live in [`../research/comprehensive-excel-ecosystem-and-local-inventory.md`](../research/comprehensive-excel-ecosystem-and-local-inventory.md).

---

## 1. Side-by-Side Comparison Matrix

| Repository / Project | Format & Count | Primary Strength & Verified Scope | What It Lacks vs. `excel-agent-skills` | Ideal Use Case |
| :--- | :---: | :--- | :--- | :--- |
| **`excel-agent-skills` (This Repo)** | **21 Skills** (`1` Orchestrator + `20` Specialists) + `4` `.bas` Modules + Live `.xlsx` + EN/AR PDFs | **Full-spectrum Excel, Sheets, Accounting & ERP library across 5 domains:** Company Interface App Shell (LTR/RTL, RibbonX, `xlSheetVeryHidden` RBAC), Shortcuts/Printing, Forms/Validation, Macro Recorder, Production VBA + UserForms/CRUD/micro-UX, Office Scripts/Power Automate, Dynamic Arrays/`LAMBDA`/`GROUPBY`, Cleaning/Arabic normalization, Power Query M, MegaStat/`STAT 110`, Pivot/Data Model/DAX, McKinsey visuals, Dashboards/micro-UX, Accounting/POS/Inventory/HR/CMMS, Odoo/Zoho/SAP/Onyx bridges, Google Sheets/Apps Script/`n8n`, Copilot/`=PY()`/`openpyxl`. Grounded in **`17,160` videos + `120` local MP4s**, **132-entry encyclopedia**, **LTR/RTL/CJK/locale protocol**, and **2-round intake**. | Dedicated IB **DCF/LBO/WACC** valuation skill and **MCP/forensic `audit-xls`** skill *(see Gap Analysis in audit doc — candidates #22 & #23!)* | End-to-end Company OS workbooks, VBA/Macros, bilingual EN/AR teams, SME accounting/ERP cutover, and full Excel+Sheets coverage |
| **`anthropics/skills` (`skills/xlsx`)** | **1 Skill** | Official Anthropic baseline for programmatic `.xlsx`/`.xlsm`/`.csv` creation, editing, `openpyxl`/`pandas` formulas, financial color-coding, and `recalc.py` zero-error validation. | Single general skill — no Company UI shell, VBA UserForms, Arabic RTL, RibbonX, ERP CSVs, or Google Sheets | Minimal official single-skill baseline for Python `.xlsx` I/O & formula checks |
| **`anthropics/financial-services`** (`xlsx-author`, `audit-xls`, `clean-data-xls`) | **Vertical Plugin Suite** | Institutional IB/PE/ER workflows: banker-grade blue/black/green modeling standards, `Inputs` isolation, balance checks, and multi-scope (`Selection`/`Sheet`/`Model`) forensic spreadsheet auditing (overrides, unit mismatches, off-by-one `SUM`). | No Company Interface UI, VBA/UserForms, POS/Inventory/HR, Odoo/Zoho, MegaStat, or multilingual RTL/separator protocol | Investment banking, equity research, and deep financial-model auditing |
| **`iOfficeAI/OfficeCLI`** (`officecli-xlsx`, `officecli-financial-model`) | **2 Excel Skills** + Single Binary CLI | Zero-Office-install CLI generating 3-statement, DCF, LBO, SaaS ARR, debt schedules, sensitivity analyses & CFO 4-color standards. | CLI-locked runtime; no desktop VBA/UserForms, RibbonX, MegaStat, Arabic RTL/BiDi, or Odoo/Zoho bridges | Zero-Office automated financial model generation inside OfficeCLI |
| **`skillsaas/microsoft-excel`** | **1 Bundled Skill Pack** | `.xlsx`/`.xlsm`/`.csv` safety (leading zeros), `defusedxml` XML hardening, headless LibreOffice `recalc.py`, PQ/VBA/Office.js references. | Single monolithic skill; lighter on executive UI shells, business apps, accounting/ERP, and Arabic RTL | Safe Python/LibreOffice spreadsheet manipulation with XML hardening |
| **`Major-AI-Skills/skills/microsoft-excel`** | **1 Skill** | Table-first Principal Spreadsheet Analyst covering structured refs, Power Query M, Office Scripts (TypeScript), and VBA guidelines. | No UserForm CRUD apps, ERP migration templates, MegaStat, live showcase workbook, or EN/AR PDF guides | Concise single-skill architectural prompt for M365 analysts |
| **`claude-office-skills/skills`** | **Modular Suite** | Includes DCF Model Builder (SEC data, WACC, sensitivity, LibreOffice recalc), Power Query & color-coding conventions. | Western finance focus; no Company UI shell, Arabic normalization, or Odoo/Zoho/Onyx migration | Automated DCF valuation workflows with Python/LibreOffice |
| **`agentii-ai/agentii-investment-intelligence`** & **`DogInfantry/sellside-research-engine`** | **Domain Suites** | Live SEC XBRL filing ingestion → automated equity-research DCF, Comps & LBO `.xlsx` generation. | US public-equities/SEC specific only | Institutional sell-side & buy-side equity research |
| **`haris-musa/excel-mcp-server`** *(~4,300+ stars\*)* | **MCP Server** (Python / `openpyxl`) | Cross-platform (Win/Mac/Linux) MCP tool server creating charts, PivotTables, slicers & formulas with zero Excel install. | Tool server (not a craft/architecture skill); cannot evaluate live Excel COM formulas or run VBA/Power Query | Giving Claude/Cursor/Copilot direct headless `.xlsx` read/write tools |
| **`negokaz/excel-mcp-server`** *(~1,100+ stars\*)* | **MCP Server** (Node.js) | `.xlsx`/`.xlsm`/`.xltx`/`.xltm` R/W, validation, CF, VBA execution + live editing & sheet screenshots on Windows. | Live editing/screenshot features require Windows desktop Excel | Live Windows Excel editing & visual capture via MCP |
| **`jonemo/openpyxl-mcp-server`** | **MCP Server** (Python) | Lightweight headless `.xlsx` reader/extractor wrapping `openpyxl`. | Read/extract focus; no live session, macros, or rich chart/UI builders | Minimal read-only `.xlsx` inspection via MCP |
| **`hyunjae-labs/xlwings-mcp-server`** | **MCP Server** (Python / `xlwings`) | Persistent live desktop Excel COM sessions for formula evaluation, native charts & PivotTables. | Requires active local desktop Excel installation | Real-time Excel COM automation from MCP clients |
| **`duckdb-skills` / MotherDuck Skills** | **Analytics Skills** | High-speed SQL (`read_any`) over multi-sheet `.xlsx`, CSV & Parquet files for joins, window functions & profiling. | Query engine only — no formatted Excel dashboards, formulas, VBA, or print setups | Fast analytical exploration over huge spreadsheet drops |

*\*Approximate star counts surfaced in public search snippets as of Dec 2026; unverified counts for other repos are intentionally omitted.*

---

## 2. How to Pick the Right Tool (Fair Credit Where Due)

- **Pick `anthropics/skills` (`skills/xlsx`)** for the **smallest official single-file baseline** covering `openpyxl`/`pandas` creation & formula checks.
- **Pick `anthropics/financial-services` (`xlsx-author`, `audit-xls`)** or **`iOfficeAI/OfficeCLI`** when your #1 job is **institutional IB/PE DCF, LBO, 3-statement valuation, or deep formula-override auditing**.
- **Pick `skillsaas/microsoft-excel`** if you want **standalone `defusedxml` + LibreOffice `recalc.py`** safety inside a single skill package.
- **Pick `haris-musa/excel-mcp-server`**, **`negokaz/excel-mcp-server`**, or **`xlwings-mcp-server`** when you need a **live MCP tool layer** (not instructions) so your agent can directly mutate `.xlsx`/`.xlsm` files or running Excel sessions.
- **Pick `duckdb-skills`** when exploring **gigabyte-scale multi-sheet Excel/CSV/Parquet drops** with SQL before loading results back to Excel.
- **Pick `excel-agent-skills` (this 21-skill library)** when you want:
  1. **Full Company-OS Breadth:** 21 ultra-lean single-responsibility skills across **5 full domains** (UI App Shell, VBA/Macros/UserForms, Formulas/PQ/MegaStat, BI/McKinsey Charts, Accounting/POS/Inventory/HR/Odoo/Zoho/Sheets/AI).
  2. **Empirical Grounding:** Distilled from **`17,160` verified YouTube videos** (`4,663.4 h`) + **`120` local MP4s** (`2.84 GB`) with zero fabricated stats.
  3. **Production Proof, Not Just Prompts:** `4` pure-ASCII reusable VBA `.bas` modules (`modErrorAndSpeed`, `modCompanyUI`, `modCRUDAndSearch`, `modExportPDF`) + live 7-tab `Excel_Company_Interface_Showcase.xlsx` (incl. Arabic RTL!) + EN & AR illustrated PDF guides.
  4. **Global Multilingual & Locale Reliability:** Native **LTR / RTL / CJK / Indic / BiDi**, `,` vs `;` formula rules (never `.FormulaLocal`), `A4` vs `Letter`, `UTF-8` BOM vs no-BOM CSVs, and pure-ASCII `ChrW`/`Strings` VBA.
  5. **Structured Agency Intake & Portable Swarm:** 2-round discovery interview + fast-track defaults + Mode A (`/swarm`) / Mode B (5-pass `<150`-token handoff).

---

## 3. Recommended Complementary Pairing Stack

Because `excel-agent-skills` follows the open **`SKILL.md`** standard, pair tools instead of choosing blindly:

| Layer | Best-in-Class Choice |
| :--- | :--- |
| **Craft, Architecture, UI, VBA, Accounting/ERP & RTL Rules** | **`excel-agent-skills`** (this repo) |
| **Direct File Tool Execution (Linux/Mac/CI, zero Excel)** | `haris-musa/excel-mcp-server` or Python `openpyxl` / `xlsxwriter` + LibreOffice `recalc.py` |
| **Live Running Excel COM / VBA / Screenshot Capture (Windows)** | `negokaz/excel-mcp-server` or `xlwings-mcp-server` |
| **Heavy Multi-File SQL Profiling Before Excel** | `duckdb-skills` (`read_any`) |
| **Enterprise BI Beyond Excel** | Companion `skils Power BI/` (`10` standalone Power BI skills) |
| **Board-Deck Visual Polish & `.pptm` Macros** | Companion `powerpoint-agent-skills` (`26` + Skill #27 `ppt-vba-macros-and-micro-interactions`) |
