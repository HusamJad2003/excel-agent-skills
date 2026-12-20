---
name: excel-vba-core-and-error-handling
description: Production VBA speed guards, Variant arrays, Dictionary, error logs, events, RTL, PPT bridge.
---

# Excel VBA Core & Error Handling

Production **VBA**: **`Option Explicit`**, speed guards, **`Variant` arrays**, late-bound **`Dictionary`**, **`On Error GoTo`** logs, events, **Arabic/RTL**, and **Excel-to-PPT VBA**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Writing/debugging modular `.bas` files, workbook events, or 100x-faster bulk processors.
- Automating PowerPoint decks from Excel mapping tables (`.`-prefixed `Alt+F10` shapes).

## Hard Engineering & Multilingual Guards
- **ALWAYS** use **`Option Explicit`**, `Long` row counters, **`EnterFastMode` / `ExitFastMode`** in `CleanExit:`, and **`SysErrorLog`**.
- **ALWAYS** route buttons via **one shared parameterized macro**; **NEVER** leave bare `On Error Resume Next`.
- **Unicode / RTL:** Pure-ASCII `.bas`, **`ChrW`** labels, **`ADODB.Stream` UTF-8**, **`DisplayRightToLeft = True`**.
- **PPT Bridge:** Check `Microsoft PowerPoint Object Library` (or late-bind) + `.`-prefixed Selection Pane IDs.
- **Verify:** **Compile VBAProject**, `F8`, forced-error state restore, reuse `templates/vba_modules/*.bas`.

## Full Reference
- [vba-performance-arrays-and-dictionary.md](./references/vba-performance-arrays-and-dictionary.md) — Speed guard, arrays, `Dictionary`, debugging & `modErrorAndSpeed.bas`.
- [error-handling-events-rtl-and-ppt-bridge.md](./references/error-handling-events-rtl-and-ppt-bridge.md) — Error log, events, `ChrW`/UTF-8/RTL & PPT bridge.
