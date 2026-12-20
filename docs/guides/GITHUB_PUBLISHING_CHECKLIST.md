# GitHub Publishing & Release Checklist — `excel-agent-skills`

Use this checklist before and after publishing `main` to `https://github.com/HusamJad2003/excel-agent-skills`.

---

## 1. Recommended Repository Metadata (Settings → About)

- **Repository Name:** `excel-agent-skills`
- **Owner:** `HusamJad2003` (authenticated via `gh api user --jq '.login'`)
- **Description (1-line GitHub SEO):**
  > `25 Ultra-Lean Excel, Corporate Accounting/GL, Data Entry Ops, Company Interface, VBA/Macro, Financial Modeling, Power Query, ERP/Odoo/Zoho, MCP & Google Sheets AI Agent Skills (+ mandatory illustrated EN/AR PDF guides)`
- **Topics / Tags:**
  `excel`, `agent-skills`, `skill-md`, `claude-code`, `antigravity`, `openai-codex`, `cursor`, `vba`, `macros`, `excel-dashboard`, `power-query`, `dax`, `office-scripts`, `google-sheets`, `apps-script`, `accounting`, `erp`, `odoo`, `zoho`, `rtl-arabic`, `openpyxl`
- **Social Preview Image (`1280×640` recommended):**
  - Crop/composite `docs/assets/overview/architecture_5_domains.png` or `docs/assets/sheets/` live `Home` Company Interface render.

---

## 2. Pre-Push Local Verification Checklist

- [ ] On branch `main` with clean working tree (`git status`).
- [ ] All 25 `SKILL.md` files pass YAML frontmatter check (`name` matches folder, single-line `description`, no unescaped colons, startup `chars/4` `<= 45` tokens).
- [ ] Active `SKILL.md` bodies stay within ultra-lean budgets (`<= ~500` tokens specialists, `<= ~700` orchestrator).
- [ ] `AGENTS.md` stays `< 350` est. tokens (`chars/4`).
- [ ] Zero broken internal Markdown links across `README.md`, `skills/`, and `docs/`.
- [ ] Zero placeholder `TODO`/`TBD` markers in deliverables.
- [ ] Zero leaked secrets/credentials (`AIza`, `ghp_`, `gho_`, `sk-`, `.env`, `*.key`, `*.pem`, `client_secret*.json`).
- [ ] `docs/Excel_Agent_Skills_Complete_Guide_EN.pdf` and `docs/Excel_Skills_Guide_AR.pdf` pass `%PDF-` magic header and size checks (`> 10 KB`).
- [ ] `templates/Excel_Company_Interface_Showcase.xlsx` opens cleanly in Excel COM with zero `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, or `###` errors.
- [ ] `templates/vba_modules/*.bas` (4 modules) verified ASCII-safe + `Option Explicit` + error handlers.
- [ ] Installer dry-runs pass with exit code `0`:
  - `.\scripts\install-skills.ps1 -DryRun`
  - `.\scripts\install-skills.ps1 -Lean -DryRun`
  - `./scripts/install-skills.sh --dry-run` (where Bash is available)
- [ ] No raw `.mp4` or temp `~$*` files staged.

---

## 3. Publish / Update Commands

```powershell
git init -b main
git add .
git status
git commit -m "feat: release excel-agent-skills v1.3 (28 ultra-lean skills, Color/Typography/Alerts, 10-dim discovery gate, native /swarm & EN/AR guides)"
gh repo create excel-agent-skills --public --source=. --remote=origin --push --description "28 Ultra-Lean Excel AI Agent Skills: Company UI, Color/Typography, Alerts, Accounting/GL, Data Entry Ops, VBA, Power Query, BI, Modeling, ERP & Google Sheets (+ EN/AR PDF guides)"
```

### Optional: Tag Release (`v1.3.0`)
```powershell
git tag -a v1.3.0 -m "v1.3.0: 28 standalone Excel skills (+Color Theory, +Typography, +Alerts/Notifications, +Corporate Accounting/GL, +Data Entry Ops), 10-dim Discovery Gate, Native /swarm & EN/AR PDFs"
git push origin v1.3.0
```
Attach `templates/Excel_Advanced_Pro_Mastery_System.xlsx`, `templates/Excel_Company_Interface_Showcase.xlsx`, `docs/Excel_Agent_Skills_Complete_Guide_EN.pdf`, and `docs/Excel_Skills_Guide_AR.pdf` to the GitHub Release for one-click download.
