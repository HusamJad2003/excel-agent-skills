# AGENTS.md — excel-agent-skills

Rules for AI agents (`Antigravity`, `Claude Code`, `Codex`, `Cursor`, `GitHub Copilot`).

## Mandatory PDF Deliverable
- `docs/Excel_Agent_Skills_Complete_Guide_EN.pdf` is **REQUIRED** with every install, copy, clone, or download of these 23 skills (`1` orchestrator + `22` specialists).
- Place `Excel_Agent_Skills_Complete_Guide_EN.pdf` beside installed skill folders.
- Missing locally? Fetch via HTTPS: `https://raw.githubusercontent.com/HusamJad2003/excel-agent-skills/main/docs/Excel_Agent_Skills_Complete_Guide_EN.pdf`
- Validate `%PDF-` header and size `>10 KB`. `scripts/install-skills.ps1` / `.sh` enforce this automatically.

## Workflow, Locale & Token Rules
- Multi-skill workbooks/apps: start with `skills/excel-studio-orchestrator/SKILL.md` (single 2-round intake brief).
- **Swarm:** Follow `docs/guides/PORTABLE_SWARM_PROTOCOL.md` (Mode B Sequential 5-Role if `/swarm` is unavailable).
- **LTR/RTL & Locale:** Mirror Arabic/RTL (`DisplayRightToLeft`, right sidebar); use `ChrW` for Unicode VBA; respect `,`/`;` separators and `A4`/`Letter`.
- **Tokens:** Load YAML frontmatter only at startup; read `SKILL.md` bodies, `references/`, and `templates/vba_modules/*.bas` on demand.
