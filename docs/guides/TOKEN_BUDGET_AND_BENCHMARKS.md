# Token Budget & Context Benchmarks (`excel-agent-skills` v7.2 Ultra-Lean — 23 Skills)

> **v7.2 Re-Measurement (Dec 20, 2026 — after deepening 3 Advanced Excel refs):** `23` `SKILL.md` + `46` `references/*.md` = **`501,667` bytes** · **Startup `FM` = `917` est. tok (unchanged!)** · `BODY` = **`9,228`** · Active sum = **`10,145`** (`avg ~441`) · On-demand `references/` = **`113,929` est. tok** (`+2,693` pure Advanced Excel depth, zero startup bloat!). Per-skill table below preserves the v1.0 baseline breakdown.

Measured directly across every file inside `skills/` (**`23`** `SKILL.md` files and **`46`** `references/*.md` files: **`490,583` bytes total** at v1.0 baseline) plus **`4`** reusable VBA `.bas` template modules inside `templates/vba_modules/` (**`62,624` bytes**).

> **True Progressive Disclosure (IDE-Safe):** All **23** YAML headers consume only **`917` est. tokens** (`856` YAML-payload-only excluding `---` delimiters — avg **`~37–40` tokens/skill**), or just **`36` est. tokens (`34` payload-only)** in **`-Lean`** mode (nesting 22 specialists inside `excel-studio-orchestrator/specialists/`).
>
> **Tokenizer & Methodology Disclosure:** Two transparent, reproducible UTF-8 estimators (no `tiktoken` assumed):
> - **`chars / 4` (ceiling, matching `powerpoint-agent-skills`):** `math.ceil(len(x) / 4)` inclusive of `---` YAML frontmatter delimiters (`917` startup / `10,096` active).
> - **YAML-payload-only (`overview` chart label):** `sum(len(yaml_body_stripped) / 4)` = **`855.8` (`856` startup / `34` `-Lean` / `10,082` active)**.
> - **`words × 1.33`:** `math.ceil(len(x.split()) * 1.33)` (**`542`** startup / **`5,813`** active).
> All values are **estimated tokens**, never claimed as model-specific BPE counts.

![v7.1 Ultra-Lean Startup and Active Token Footprint Across All 23 Skills](../assets/overview/token_budget_breakdown.png)
*Light editorial chart generated programmatically via Chromium SVG (`docs/assets/overview/token_budget_breakdown.png`). Chart headers show YAML-payload-only counts (`856` startup / `34` `-Lean`).*

---

## 1. Layer-by-Layer Summary (`23` Skills + `4` VBA Modules)

| Layer / Scenario | `chars / 4` (incl. `---`, ceil) | YAML-payload-only (`chars/4`) | `words × 1.33` (ceil) | Files |
| :--- | ---: | ---: | ---: | ---: |
| **Startup (`-Lean` Orchestrator Only)** | **`36`** | **`34`** | **`23`** | `1` header |
| **Startup Discovery (All 23 YAML Headers)** | **`917`** | **`856`** | **`542`** | `23` headers |
| **All `SKILL.md` Bodies** | **`9,179`** | — | **`5,271`** | `23` bodies |
| **Avg 1-Skill Active (`fm + body`)** | **`439`** | **`438`** | **`253`** | `1` skill |
| **All Active (`fm + body` sum)** | **`10,096`** | **`10,082`** | **`5,813`** | `23` `SKILL.md` |
| **On-Demand `references/` (loaded 1 at a time)** | **`111,236`** | — | **`80,941`** | `46` `.md` files |
| **Full Markdown Skill Library (`fm+body+refs`)** | **`121,332`** | — | **`86,754`** | `69` `.md` files |
| **Reusable VBA Templates (`templates/vba_modules/`)** | **`15,265`** | — | **`8,246`** | `4` `.bas` files (`62,624` B) |
| **Companion `AGENTS.md` Rule File** | **`308`** | — | **`173`** | `1` file (`1,229` B) |

*(Typical single-task load = `1` Orchestrator body + `2` Specialist bodies + `1`–`2` targeted `references/*.md` files — never all 46 references at once!)*

---

## 2. Full 23-Skill Token Table

| # | Skill | Startup `fm` (`c/4` incl. `---`) | Payload `fm` (no `---`) | Body (`c/4`) | **Active `fm+body` (`w×1.33`)** | Refs (`#` / `c/4`) | MD Total (`c/4`) |
| :-: | :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | `excel-studio-orchestrator` | **`36`** | `34` | `622` | **`658`** (`324`) | `2` / `5,998` | `6,656` |
| 2 | `excel-company-interface-app-shell` | **`40`** | `38` | `446` | **`486`** (`287`) | `2` / `5,668` | `6,154` |
| 3 | `excel-ribbon-buttons-and-shortcuts` | **`40`** | `38` | `398` | **`438`** (`270`) | `2` / `4,752` | `5,190` |
| 4 | `excel-spreadsheet-design-and-themes` | **`41`** | `38` | `431` | **`472`** (`286`) | `2` / `3,341` | `3,813` |
| 5 | `excel-printing-pdf-and-page-setup` | **`40`** | `38` | `372` | **`412`** (`250`) | `2` / `3,448` | `3,860` |
| 6 | `excel-forms-data-entry-and-validation` | **`41`** | `39` | `384` | **`425`** (`257`) | `2` / `3,869` | `4,294` |
| 7 | `excel-macro-recorder-and-no-code-automation` | **`41`** | `38` | `388` | **`429`** (`255`) | `2` / `5,090` | `5,519` |
| 8 | `excel-vba-core-and-error-handling` | **`39`** | `37` | `383` | **`422`** (`228`) | `2` / `5,505` | `5,927` |
| 9 | `excel-vba-userforms-and-crud-apps` | **`38`** | `36` | `407` | **`445`** (`258`) | `2` / `6,657` | `7,102` |
| 10 | `excel-office-scripts-and-power-automate` | **`39`** | `37` | `397` | **`436`** (`249`) | `2` / `4,452` | `4,888` |
| 11 | `excel-formulas-dynamic-arrays-and-lambda` | **`42`** | `40` | `336` | **`378`** (`199`) | `2` / `5,587` | `5,965` |
| 12 | `excel-data-cleaning-and-tables` | **`40`** | `38` | `379` | **`419`** (`235`) | `2` / `3,902` | `4,321` |
| 13 | `excel-power-query-etl-and-m-code` | **`40`** | `38` | `362` | **`402`** (`246`) | `2` / `4,570` | `4,972` |
| 14 | `excel-statistics-and-megastat-addin` | **`40`** | `37` | `380` | **`420`** (`229`) | `2` / `4,260` | `4,680` |
| 15 | `excel-pivot-tables-data-model-and-dax` | **`41`** | `39` | `372` | **`413`** (`235`) | `2` / `3,944` | `4,357` |
| 16 | `excel-charts-visuals-and-mckinsey-graphics` | **`41`** | `39` | `386` | **`427`** (`240`) | `2` / `3,872` | `4,299` |
| 17 | `excel-interactive-dashboards-and-micro-ux` | **`42`** | `40` | `399` | **`441`** (`243`) | `2` / `3,952` | `4,393` |
| 18 | `excel-accounting-inventory-pos-and-hr-apps` | **`39`** | `37` | `362` | **`401`** (`239`) | `2` / `7,462` | `7,863` |
| 19 | `excel-erp-odoo-zoho-migration-and-bridge` | **`40`** | `37` | `386` | **`426`** (`283`) | `2` / `5,201` | `5,627` |
| 20 | `excel-google-sheets-and-apps-script` | **`39`** | `36` | `400` | **`439`** (`254`) | `2` / `5,913` | `6,352` |
| 21 | `excel-ai-copilot-python-and-openpyxl` | **`40`** | `37` | `410` | **`450`** (`251`) | `2` / `5,286` | `5,736` |
| 22 | `excel-financial-modeling-and-valuation` | **`39`** | `37` | `378` | **`417`** (`245`) | `2` / `4,118` | `4,535` |
| 23 | `excel-audit-and-mcp-workbook-control` | **`39`** | `36` | `401` | **`440`** (`250`) | `2` / `4,389` | `4,829` |
| **Σ** | **All 23 Skills Total** | **`917`** | **`864` (`856` flt)** | **`9,179`** | **`10,096`** (`5,813`) | **`46` / `111,236`** | **`121,332`** |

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
    print(f"{d.name:44s} fm={c4[0]:2d} body={c4[1]:3d} active={c4[0]+c4[1]:3d} refs={c4[2]:4d}")
```
