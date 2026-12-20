---
name: excel-company-interface-app-shell
description: Desktop-app Company Interfaces in Excel with splash, RTL sidebar, kiosk mode, and role security.
---

# Excel Company Interface & App Shell

Build **desktop-app Company Interfaces** in Excel: Launchpad, Dark/Light Navigation Sidebar (LTR & RTL mirrored), KPI Header, kiosk mode, `xlSheetVeryHidden` roles, and safe exit/restore macros.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md) · VBA: [`modCompanyUI.bas`](../../templates/vba_modules/modCompanyUI.bas)

## When to Use
- Turning raw `.xlsx`/`.xlsm` workbooks into branded Company Portals, POS/ERP hubs, or executive app shells.
- Choosing **No-VBA `Ctrl+K` sidebars** (Web/Mac-safe) vs **VBA Kiosk + Role Login** (`.xlsm`).

## Hard Engineering & Multilingual Guards
- **ALWAYS** keep frozen shell coords, gridlines OFF (`Alt+W+V+G`), one shared `Application.Caller` nav macro (or `Ctrl+K`), and a visible **`Restore Excel UI`** button + `BeforeClose`/`Deactivate` recovery.
- **ALWAYS** mirror RTL via `ws.DisplayRightToLeft = True` (`Col A:C` shifts right automatically), keep tab/shape IDs ASCII (`nav_Home`), and load UI labels from `tbl_i18n` (`ChrW` fallback).
- **NEVER** claim `xlSheetVeryHidden` is cryptographic DRM (it is UX gating), duplicate nav macros, trap users with hidden Ribbon/Formula Bar, **mash `Arabic / English` slash clutter onto active UI labels**, put wall-of-text password dumps on `Home`, or expose `Expected_Cash` in `BLIND` mode (`Counted_Cash` MUST equal `SUM(denom*qty)`!).
- **Verify:** All nav tabs load cleanly, every Alert Center row is a clickable **`HYPERLINK`**, single active UI language (via `AR/EN` toggle), RTL mirrors sidebar right with a `2.0–2.5` gutter, and `Close` restores Excel chrome.

## Full Reference
- [app-shell-architecture-and-no-vba-sidebar.md](./references/app-shell-architecture-and-no-vba-sidebar.md) — 5-zone grid, Brand Kits, `Ctrl+K` & curved PPT `Fragment` sidebar, RTL mirroring.
- [kiosk-mode-role-security-and-restore-macros.md](./references/kiosk-mode-role-security-and-restore-macros.md) — Ribbon hide/restore VBA, `xlSheetVeryHidden` RBAC, `#If Mac` & compatibility matrix.
