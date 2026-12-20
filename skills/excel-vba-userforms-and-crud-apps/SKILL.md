---
name: excel-vba-userforms-and-crud-apps
description: VBA UserForm apps, login/roles, MultiPage shell, CRUD search, flat UI micro-UX, receipts.
---

# Excel VBA UserForms & CRUD Desktop Apps

Desktop **UserForm** apps: **Splash/Login** + **`xlSheetVeryHidden`** roles, **`MultiPage`** shells, **`ListObject` CRUD/search**, **flat-UI micro-UX**, toasts, progress bars, images & PDF receipts.

> **Protocol:** [`UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md`](../../docs/guides/UNIVERSAL_MULTILINGUAL_AND_INTAKE_PROTOCOL.md)

## When to Use
- Building POS, Inventory, HR, CRM, or Maintenance desktop apps inside Excel behind a UserForm shell.
- Adding role-based login, flat hover/press buttons, live `ListBox` filtering, or PDF receipts.

## Hard Engineering & Multilingual Guards
- **ALWAYS** bind CRUD to **`ListObject` Tables** via `Variant` arrays + unique ID, never fixed rows.
- **ALWAYS** note VBA hashes are **UX gating only (not cryptographic security)** — no plaintext secrets.
- **ALWAYS** keep >=1 visible sheet before hiding others; restore chrome in **`Workbook_BeforeClose`**.
- **Multilingual / RTL:** ASCII control IDs, **`ChrW`** captions, `RightToLeft`, localized `MsgBox`.
- **NEVER** hide `Application.Visible` without an admin escape hatch and tested `QueryClose`.
- **Verify:** CRUD, `Next`/`Prev`, search, missing-image fallback & receipt PDF (`modCRUDAndSearch.bas`, `modExportPDF.bas`).

## Full Reference
- [login-multipage-and-crud-architecture.md](./references/login-multipage-and-crud-architecture.md) — Login, salted hash, `xlSheetVeryHidden`, `MultiPage` & CRUD.
- [flat-ui-micro-interactions-and-receipts.md](./references/flat-ui-micro-interactions-and-receipts.md) — Flat buttons, hover/press micro-UX, tooltips, toasts, progress & receipts.
