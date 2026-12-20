---
name: excel-macro-recorder-and-no-code-automation
description: Macro Recorder, Relative refs, PERSONAL.XLSB, Paste Values forms, .xlsm & Unblock safety.
---

# Excel Macro Recorder & No-Code Automation

Zero-code automation: **Macro Recorder**, **Relative/Absolute** refs, **`PERSONAL.XLSB`**, **Form Control transfer forms**, and **`.xlsm` / Unblock** safety.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Recording repeatable report formatting or one-click database submissions with zero VBA.
- Building locked **Data Entry & Transfer Forms** (`Form Controls`, `Data Validation`, `Paste Values`).
- Storing utilities in `PERSONAL.XLSB` or unblocking trusted `.xlsm` files safely.

## Hard Engineering & Multilingual Guards
- **ALWAYS** save as **`.xlsm`** (or `.xlsb`) and record **Paste Values** when transferring rows to a database sheet.
- **ALWAYS** toggle **`Use Relative References`** deliberately and store personal macros in **`PERSONAL.XLSB`**.
- **ALWAYS** use **Trusted Locations** or Windows **`Unblock`**; **NEVER** blindly enable all macros.
- **Multilingual:** ASCII macro IDs, `Alt + Down` / `Tab` cues, unlocked inputs tested in `DisplayRightToLeft`.
- **Verify:** Reopen `.xlsm`, submit twice, confirm zero overwritten rows and a restore path for hidden chrome.

## Full Reference
- [macro-recorder-and-transfer-forms.md](./references/macro-recorder-and-transfer-forms.md) — Relative vs Absolute, 5-step form, buttons & traps.
- [personal-xlsb-and-macro-security.md](./references/personal-xlsb-and-macro-security.md) — `PERSONAL.XLSB`, `.xlsm` guard, Trusted Locations & `Unblock`.
