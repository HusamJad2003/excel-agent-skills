# Token Budget & Context Benchmarks (`excel-agent-skills` v1.3 — 28 Skills)

> **v1.3 Live Measurement (Dec 20, 2026 — adding `#26` Color Theory, `#27` Typography & Cell Styling, `#28` Alerts & Notifications):**
> `28` `SKILL.md` + `56` `references/*.md` = **`575,009` bytes** · **Startup `-Lean` = `36` est. tok (`34` payload)** · **Startup Full (`FM` incl. `---`) = `1,114` est. tok (`1,040` payload, `words×1.33 = 665`)** · `BODY` = **`11,515`** · Active sum = **`12,629`** (`avg ~451`, `words×1.33 = 7,329`) · On-demand `references/` = **`129,226` est. tok** (`56` files, loaded 1–4 at a time) · `AGENTS.md` = **`284` est. tok**.
> - `#26 excel-color-theory-and-palettes`: `fm=38`, `body=433`, `active=471`
> - `#27 excel-typography-fonts-and-cell-styling`: `fm=41`, `body=447`, `active=488`
> - `#28 excel-alerts-notifications-and-reminders`: `fm=42`, `body=494`, `active=536`
> - `excel-studio-orchestrator`: `fm=36`, `body=688`, `active=724`
>
> *(Table below preserves the v1.2 25-skill baseline per-skill breakdown.)*

Measured directly across every file inside `skills/` (**`25`** `SKILL.md` files and **`50`** `references/*.md` files: **`549,399` bytes total**) plus **`4`** reusable VBA `.bas` template modules inside `templates/vba_modules/` (**`62,624` bytes**).

> **True Progressive Disclosure (IDE-Safe):** All **25** YAML headers consume only **`993` est. tokens** (`927` YAML-payload-only excluding `---` delimiters — avg **`~37–40` tokens/skill**), or just **`36` est. tokens (`34` payload-only)** in **`-Lean`** mode (nesting 24 specialists inside `excel-studio-orchestrator/specialists/`).
>
> **Tokenizer & Methodology Disclosure:** Two transparent, reproducible UTF-8 estimators (no `tiktoken` assumed):
> - **`chars / 4` (ceiling, inclusive of `---` delimiters):** `math.ceil(len(x) / 4)` (**`993`** startup / **`11,097`** active).
> - **YAML-payload-only (`overview` chart label):** `sum(len(yaml_body_stripped) / 4)` = **`926.8` (`927` startup / `34` `-Lean` / `11,079` active)**.
> - **`words × 1.33`:** `math.ceil(len(x.split()) * 1.33)` (**`592`** startup / **`6,417`** active).
> All values are **estimated tokens**, never claimed as model-specific BPE counts.

![Excel v1.2 Startup and Active Token Footprint Across All 25 Skills](../assets/overview/token_budget_breakdown.png)
*Light editorial chart generated programmatically via Chromium SVG (`docs/assets/overview/token_budget_breakdown.png`). Chart headers show YAML-payload-only counts (`927` startup / `34` `-Lean`).*

---

## 1. Layer-by-Layer Summary (`25` Skills + `4` VBA Modules)

| Layer / Scenario | `chars / 4` (incl. `---`, ceil) | YAML-payload-only (`chars/4`) | `words × 1.33` (ceil) | Files |
| :--- | ---: | ---: | ---: | ---: |
| **Startup (`-Lean` Orchestrator Only)** | **`36`** | **`34`** | **`23`** | `1` header |
| **Startup Discovery (All 25 YAML Headers)** | **`993`** | **`927`** | **`592`** | `25` headers |
| **All `SKILL.md` Bodies** | **`10,104`** | — | **`5,825`** | `25` bodies |
| **Avg 1-Skill Active (`fm + body`)** | **`444`** | **`443`** | **`257`** | `1` skill |
| **All Active (`fm + body` sum)** | **`11,097`** | **`11,079`** | **`6,417`** | `25` `SKILL.md` |
| **On-Demand `references/` (loaded 1 at a time)** | **`124,392`** | — | **`90,283`** | `50` `.md` files |
| **Full Markdown Skill Library (`fm+body+refs`)** | **`135,489`** | — | **`96,700`** | `75` `.md` files |
| **Reusable VBA Templates (`templates/vba_modules/`)** | **`15,265`** | — | **`8,246`** | `4` `.bas` files (`62,624` B) |
| **Companion `AGENTS.md` Rule File** | **`284`** | — | **`161`** | `1` file (`1,135` B) |

*(Typical single-task load = `1` Orchestrator body + `2` Specialist bodies + `1`–`2` targeted `references/*.md` files — never all 50 references at once!)*

---

## 2. Full 25-Skill Token Table

| # | Skill | Startup `fm` (`c/4` incl. `---`) | Payload `fm` (no `---`) | Body (`c/4`) | **Active `fm+body` (`w×1.33`)** | Refs (`#` / `c/4`) | MD Total (`c/4`) |
| :-: | :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | `excel-studio-orchestrator` | **`36`** | `34` | `651` | **`687`** (`340`) | `2` / `6,246` | `6,933` |
| 2 | `excel-company-interface-app-shell` | **`40`** | `38` | `446` | **`486`** (`287`) | `2` / `5,668` | `6,154` |
| 3 | `excel-ribbon-buttons-and-shortcuts` | **`40`** | `38` | `398` | **`438`** (`270`) | `2` / `4,752` | `5,190` |
| 4 | `excel-spreadsheet-design-and-themes` | **`41`** | `38` | `437` | **`478`** (`291`) | `2` / `3,784` | `4,262` |
| 5 | `excel-printing-pdf-and-page-setup` | **`40`** | `38` | `372` | **`412`** (`250`) | `2` / `3,448` | `3,860` |
| 6 | `excel-forms-data-entry-and-validation` | **`41`** | `39` | `392` | **`433`** (`257`) | `2` / `4,601` | `5,034` |
| 7 | `excel-macro-recorder-and-no-code-automation` | **`41`** | `38` | `388` | **`429`** (`255`) | `2` / `5,090` | `5,519` |
| 8 | `excel-vba-core-and-error-handling` | **`39`** | `37` | `383` | **`422`** (`228`) | `2` / `5,505` | `5,927` |
| 9 | `excel-vba-userforms-and-crud-apps` | **`38`** | `36` | `407` | **`445`** (`258`) | `2` / `6,657` | `7,102` |
| 10 | `excel-office-scripts-and-power-automate` | **`39`** | `37` | `397` | **`436`** (`249`) | `2` / `4,452` | `4,888` |
| 11 | `excel-formulas-dynamic-arrays-and-lambda` | **`42`** | `40` | `371` | **`413`** (`217`) | `2` / `7,096` | `7,509` |
| 12 | `excel-data-cleaning-and-tables` | **`40`** | `38` | `379` | **`419`** (`235`) | `2` / `3,902` | `4,321` |
| 13 | `excel-power-query-etl-and-m-code` | **`40`** | `38` | `362` | **`402`** (`246`) | `2` / `4,570` | `4,972` |
| 14 | `excel-statistics-and-megastat-addin` | **`40`** | `37` | `380` | **`420`** (`229`) | `2` / `4,260` | `4,680` |
| 15 | `excel-pivot-tables-data-model-and-dax` | **`41`** | `39` | `372` | **`413`** (`235`) | `2` / `3,944` | `4,357` |
| 16 | `excel-charts-visuals-and-mckinsey-graphics` | **`41`** | `39` | `386` | **`427`** (`240`) | `2` / `3,872` | `4,299` |
| 17 | `excel-interactive-dashboards-and-micro-ux` | **`42`** | `40` | `399` | **`441`** (`243`) | `2` / `3,952` | `4,393` |
| 18 | `excel-accounting-inventory-pos-and-hr-apps` | **`39`** | `37` | `416` | **`455`** (`270`) | `2` / `7,462` | `7,917` |
| 19 | `excel-erp-odoo-zoho-migration-and-bridge` | **`40`** | `37` | `386` | **`426`** (`283`) | `2` / `5,201` | `5,627` |
| 20 | `excel-google-sheets-and-apps-script` | **`39`** | `36` | `400` | **`439`** (`254`) | `2` / `5,913` | `6,352` |
| 21 | `excel-ai-copilot-python-and-openpyxl` | **`40`** | `37` | `410` | **`450`** (`251`) | `2` / `5,286` | `5,736` |
| 22 | `excel-financial-modeling-and-valuation` | **`39`** | `37` | `378` | **`417`** (`245`) | `2` / `4,118` | `4,535` |
| 23 | `excel-audit-and-mcp-workbook-control` | **`39`** | `36` | `401` | **`440`** (`250`) | `2` / `4,389` | `4,829` |
| 24 | `excel-corporate-accounting-and-gl` | **`37`** | `35` | `389` | **`426`** (`265`) | `2` / `6,078` | `6,504` |
| 25 | `excel-data-entry-operations-and-qa` | **`39`** | `37` | `404` | **`443`** (`269`) | `2` / `4,146` | `4,589` |
| **Σ** | **All 25 Skills Total** | **`993`** | **`936` (`927` flt)** | **`10,104`** | **`11,097`** (`6,417`) | **`50` / `124,392`** | **`135,489`** |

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
