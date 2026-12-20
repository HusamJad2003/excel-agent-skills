# Token Budget & Context Benchmarks (`excel-agent-skills` v1.4 — 28 Skills)

Measured directly across every file inside `skills/` (**`28`** `SKILL.md` files and **`56`** `references/*.md` files: **`581,266` bytes total**) plus **`4`** reusable VBA `.bas` template modules inside `templates/vba_modules/` (**`62,624` bytes**).

> **True Progressive Disclosure (IDE-Safe):** All **28** YAML headers consume only **`1,114` est. tokens** (`1,040` YAML-payload-only excluding `---` delimiters — avg **`~40` tokens/skill**), or just **`36` est. tokens (`34` payload-only)** in **`-Lean`** mode (nesting 27 specialists inside `excel-studio-orchestrator/specialists/`).
>
> **Tokenizer & Methodology Disclosure:** Two transparent, reproducible UTF-8 estimators (no `tiktoken` assumed):
> - **`chars / 4` (ceiling):** `math.ceil(len(x) / 4)` inclusive of `---` YAML frontmatter delimiters (**`1,114`** startup / **`12,792`** active).
> - **YAML-payload-only (no `---`):** `sum(len(yaml_body_stripped) / 4)` = **`1040.2`** (`1,040` startup / `34` `-Lean`).
> - **`words × 1.33`:** `math.ceil(len(x.split()) * 1.33)` (**`665`** startup / **`7,461`** active — `fm+body` summed).
> All values are **estimated tokens**, never claimed as model-specific BPE counts.

![Excel v1.3 Ultra-Lean Startup and Active Token Footprint Across All 28 Skills](../assets/overview/token_budget_breakdown.png)
*Light editorial chart generated programmatically via Chromium HTML/SVG (`docs/assets/overview/token_budget_breakdown.png`).*

---

## 1. Layer-by-Layer Summary (`28` Skills + `4` VBA Modules)

| Layer / Scenario | `chars / 4` (incl. `---`, ceil) | YAML-payload-only (`chars/4`) | `words × 1.33` (ceil) | Files |
| :--- | ---: | ---: | ---: | ---: |
| **Startup (`-Lean` Orchestrator Only)** | **`36`** | **`34`** | **`23`** | `1` header |
| **Startup Discovery (All 28 YAML Headers)** | **`1,114`** | **`1,040`** | **`665`** | `28` headers |
| **All `SKILL.md` Bodies** | **`11,678`** | — | **`6,796`** | `28` bodies |
| **Avg 1-Skill Active (`fm + body`)** | **`457`** | — | **`266`** | `1` skill |
| **All Active (`fm + body` sum)** | **`12,792`** | — | **`7,461`** | `28` `SKILL.md` |
| **On-Demand `references/` (loaded 1 at a time)** | **`130,599`** | — | **`95,295`** | `56` `.md` files |
| **Full Markdown Skill Library (`fm+body+refs`)** | **`143,391`** | — | **`102,756`** | `84` `.md` files |
| **Reusable VBA Templates (`templates/vba_modules/`)** | **`15,265`** | — | **`8,246`** | `4` `.bas` files (`62,624` B) |
| **Companion `AGENTS.md` Rule File** | **`284`** | — | **`161`** | `1` file |

*(Typical single-task load = `1` Orchestrator body + `1–3` Specialist bodies + `1–2` targeted `references/*.md` files — never all 56 references at once!)*

---

## 2. Full 28-Skill Token Table

| # | Skill | Startup `fm` (`c/4` incl. `---`) | Payload `fm` (no `---`) | Body (`c/4`) | **Active `fm+body` (`w×1.33`)** | Refs (`#` / `c/4`) | MD Total (`c/4`) |
| :-: | :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | `excel-studio-orchestrator` | **`36`** | `33.5` | `688` | **`724`** (`354`) | `2` / `6,246` | `6,970` |
| 2 | `excel-company-interface-app-shell` | **`40`** | `37.2` | `522` | **`562`** (`344`) | `2` / `5,668` | `6,230` |
| 3 | `excel-color-theory-and-palettes` | **`38`** | `35.8` | `433` | **`471`** (`289`) | `2` / `1,788` | `2,259` |
| 4 | `excel-typography-fonts-and-cell-styling` | **`41`** | `38.5` | `447` | **`488`** (`297`) | `2` / `1,429` | `1,917` |
| 5 | `excel-ribbon-buttons-and-shortcuts` | **`40`** | `37.2` | `398` | **`438`** (`269`) | `2` / `4,752` | `5,190` |
| 6 | `excel-spreadsheet-design-and-themes` | **`41`** | `38.0` | `437` | **`478`** (`290`) | `2` / `3,784` | `4,262` |
| 7 | `excel-printing-pdf-and-page-setup` | **`40`** | `37.8` | `372` | **`412`** (`249`) | `2` / `4,697` | `5,109` |
| 8 | `excel-forms-data-entry-and-validation` | **`41`** | `38.8` | `392` | **`433`** (`257`) | `2` / `4,601` | `5,034` |
| 9 | `excel-macro-recorder-and-no-code-automation` | **`41`** | `38.0` | `388` | **`429`** (`255`) | `2` / `5,090` | `5,519` |
| 10 | `excel-vba-core-and-error-handling` | **`39`** | `36.5` | `383` | **`422`** (`228`) | `2` / `5,505` | `5,927` |
| 11 | `excel-vba-userforms-and-crud-apps` | **`38`** | `35.5` | `407` | **`445`** (`257`) | `2` / `6,657` | `7,102` |
| 12 | `excel-office-scripts-and-power-automate` | **`39`** | `36.8` | `397` | **`436`** (`248`) | `2` / `4,452` | `4,888` |
| 13 | `excel-alerts-notifications-and-reminders` | **`42`** | `39.2` | `494` | **`536`** (`325`) | `2` / `1,606` | `2,142` |
| 14 | `excel-formulas-dynamic-arrays-and-lambda` | **`42`** | `39.2` | `371` | **`413`** (`217`) | `2` / `7,096` | `7,509` |
| 15 | `excel-data-cleaning-and-tables` | **`40`** | `37.2` | `379` | **`419`** (`235`) | `2` / `3,902` | `4,321` |
| 16 | `excel-power-query-etl-and-m-code` | **`40`** | `37.2` | `362` | **`402`** (`245`) | `2` / `4,570` | `4,972` |
| 17 | `excel-statistics-and-megastat-addin` | **`40`** | `37.0` | `380` | **`420`** (`228`) | `2` / `4,260` | `4,680` |
| 18 | `excel-pivot-tables-data-model-and-dax` | **`41`** | `38.5` | `372` | **`413`** (`235`) | `2` / `3,944` | `4,357` |
| 19 | `excel-charts-visuals-and-mckinsey-graphics` | **`41`** | `38.2` | `473` | **`514`** (`300`) | `2` / `3,872` | `4,386` |
| 20 | `excel-interactive-dashboards-and-micro-ux` | **`42`** | `39.5` | `399` | **`441`** (`243`) | `2` / `3,952` | `4,393` |
| 21 | `excel-corporate-accounting-and-gl` | **`37`** | `34.8` | `389` | **`426`** (`264`) | `2` / `6,078` | `6,504` |
| 22 | `excel-data-entry-operations-and-qa` | **`39`** | `36.2` | `404` | **`443`** (`269`) | `2` / `4,146` | `4,589` |
| 23 | `excel-accounting-inventory-pos-and-hr-apps` | **`39`** | `36.8` | `416` | **`455`** (`269`) | `2` / `7,462` | `7,917` |
| 24 | `excel-erp-odoo-zoho-migration-and-bridge` | **`40`** | `37.0` | `386` | **`426`** (`282`) | `2` / `5,201` | `5,627` |
| 25 | `excel-financial-modeling-and-valuation` | **`39`** | `36.8` | `378` | **`417`** (`245`) | `2` / `4,118` | `4,535` |
| 26 | `excel-google-sheets-and-apps-script` | **`39`** | `36.0` | `400` | **`439`** (`253`) | `2` / `5,913` | `6,352` |
| 27 | `excel-ai-copilot-python-and-openpyxl` | **`40`** | `37.0` | `410` | **`450`** (`251`) | `2` / `5,286` | `5,736` |
| 28 | `excel-audit-and-mcp-workbook-control` | **`39`** | `36.0` | `401` | **`440`** (`249`) | `2` / `4,389` | `4,829` |
| **Σ** | **All 28 Skills Total** | **`1,114`** | **`1040.2`** | **`11,678`** | **`12,792`** (`7,461`) | **`56` / `130,599`** | **`143,391`** |

---

## 3. Reproducing These Exact Numbers

```python
import pathlib, re, math
skills = sorted(p for p in pathlib.Path("skills").iterdir() if p.is_dir())
for d in skills:
    sm = (d / "SKILL.md").read_text(encoding="utf-8")
    fm, body = re.match(r"^(---\r?\n.*?\r?\n---\r?\n)(.*)$", sm, re.S).groups()
    refs = "".join(p.read_text(encoding="utf-8") for p in sorted((d / "references").rglob("*.md")))
    c4 = [math.ceil(len(x) / 4) for x in (fm, body, refs)]
    print(f"{d.name:46s} fm={c4[0]:2d} body={c4[1]:3d} active={c4[0]+c4[1]:3d} refs={c4[2]:4d}")
```
