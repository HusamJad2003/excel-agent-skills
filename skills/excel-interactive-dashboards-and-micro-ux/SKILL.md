---
name: excel-interactive-dashboards-and-micro-ux
description: Excel executive dashboards, micro-UX tabs, delta arrows, Camera Tool, checkboxes, PPT live links.
---

# Excel Interactive Dashboards & Micro-UX

Executive dashboard architecture (`Data`/`KPIs`/`Dashboard`) with tactile **micro-UX**: tabbed switchers, active pills, `▲/▼` deltas, traffic lights, Camera Tool, Checkbox/Radio trackers, Split-Screen, and PPT live links.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Multi-layer Regional, Business, HR, Cafe, or CMMS dashboards (`Gridlines` OFF).
- **Micro-UX:** Active-tab pills, `Ctrl+K` or PowerPoint-`Fragment` sidebars, `▲/▼` arrows, **Camera Tool** live pictures, Checkboxes/Option Buttons, Split-Screen.
- Live **Excel → PowerPoint** links (`Use Destination Theme & Link Data`).

## Hard Engineering & Multilingual Guards
- **ALWAYS:** Separate `Data`/`KPIs`/`Dashboard`/`Control`; prefer zero-VBA `Ctrl+K` hyperlinks for tab jumps; keep card transparency uniform (`60%`); `Snap to Grid`; use `UNICHAR(9650)`/`9660` (`▲`/`▼`) + **Okabe-Ito** colors; mirror sidebar **RIGHT** for **RTL**; finalize file paths before PPT linking.
- **NEVER:** Hardcode KPIs, write VBA solely to switch tabs, scatter PivotTables on `Dashboard`, rely on color alone, or ship untested OneDrive PPT links.
- **Verify:** Slicers, pills, checkboxes, Camera Tool, and PPT links update with zero `#REF!`/`###`.

## Full Reference
- [dashboard-architecture-navigation-and-split-screen.md](./references/dashboard-architecture-navigation-and-split-screen.md)
- [micro-ux-controls-camera-tool-and-ppt-link.md](./references/micro-ux-controls-camera-tool-and-ppt-link.md)
