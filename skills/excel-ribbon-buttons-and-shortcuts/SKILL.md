---
name: excel-ribbon-buttons-and-shortcuts
description: Official M365 Ribbon paths, 45+ Win/Mac shortcuts, QAT, customUI14.xml, and localized key-tips.
---

# Excel Ribbon Buttons, Shortcuts & Custom Ribbon XML

Canonical M365 **Ribbon paths**, **45+ Win/Mac shortcuts**, **QAT setup**, **`customUI14.xml`** branding, and localized **`,`/`;` & RTL key-tips**.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Exact Ribbon paths or fast Win/Mac shortcuts for formatting, Tables, PivotTables, forms, printing, and VBA.
- Adding a branded corporate Ribbon tab in `.xlsm`/`.xlam` via `customUI/customUI14.xml` and VBA callbacks.

## Hard Engineering & Multilingual Guards
- **ALWAYS** pair `Alt` KeyTips with canonical English Ribbon paths (KeyTips shift on AR/FR/DE/ES UI), give both Windows (`Ctrl`) and macOS (`Cmd`) keys, and keep XML `id`/`onAction` pure ASCII.
- **ALWAYS** back up `.xlsm` before editing `_rels/.rels` + `customUI/customUI14.xml`, validate UTF-8 encoding, and place callbacks inside standard `.bas` modules.
- **NEVER** use `Alt+H, B, A` (`All Borders`) on reports, fabricate `no_subs` shortcut lists, or alter the `2009/07/customui` namespace.
- **Verify:** Enable `Show add-in UI errors`, confirm zero XML load alerts, click every callback, and test `Restore UI`.

## Full Reference
- [master-ribbon-paths-and-shortcuts-atlas.md](./references/master-ribbon-paths-and-shortcuts-atlas.md) — 45+ Win/Mac shortcuts, QAT `Alt+1..7`, localized UI map & source audit.
- [custom-ribbon-xml-customui14.md](./references/custom-ribbon-xml-customui14.md) — Complete `customUI14.xml`, `.rels`, VBA callbacks, `imageMso` icons & debugging.
