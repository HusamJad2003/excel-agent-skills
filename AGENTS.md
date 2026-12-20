# AGENTS.md — excel-agent-skills (v1.2)

Standalone rules for AI agents (`Antigravity`, `Claude Code`, `Codex`, `Cursor`, `GitHub Copilot`).

## Mandatory PDF Deliverable
- `docs/Excel_Agent_Skills_Complete_Guide_EN.pdf` is **REQUIRED** beside installed folders for these **25 skills** (`1` + `24`).
- Missing? Fetch: `https://raw.githubusercontent.com/HusamJad2003/excel-agent-skills/main/docs/Excel_Agent_Skills_Complete_Guide_EN.pdf` (`%PDF-`, `>10 KB`). Enforced by `scripts/install-skills.ps1`/`.sh`.

## Hard Pre-Build Gate & Rules
- **STOP & ASK FIRST:** Read `skills/excel-studio-orchestrator/SKILL.md` and run the **Company Discovery Questionnaire** (wait for answers; skip ONLY on *"use defaults / just build it"*).
- **Swarm:** Native `/swarm` 6-role team (`orchestrator`, `accounting`, `data-entry`, `ui-shell-vba`, `formulas-bi`, `qa-verifier`) or Mode B (`docs/guides/PORTABLE_SWARM_PROTOCOL.md`).
- **Locale & RTL:** Mirror RTL (`DisplayRightToLeft`, right sidebar); `ChrW`/`tbl_i18n` in VBA; `,`/`;`, `A4`/`Letter`.
- **Tokens:** Load YAML frontmatter only at startup; read bodies, `references/`, and `.bas` on demand.
