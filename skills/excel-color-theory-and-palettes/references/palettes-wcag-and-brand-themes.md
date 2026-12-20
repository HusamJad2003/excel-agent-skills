# Excel Color Palettes, WCAG Contrast, Okabe-Ito & Theme XML

Complete color engineering manual for executive workbooks, dashboards, financial models, and corporate app shells.

---

## 1. The 60–30–10 Spreadsheet Color Rule

- **60% Neutral Canvas:** `#FFFFFF` (cards/tables) and `#F8FAFC` (sheet background) — restful on screen, cheap on toner.
- **30% Structure & Hierarchy:** Dark header/sidebar (`#0F172A` or `#1E293B`), subtle hairlines (`#E2E8F0` / `#CBD5E1`), secondary text (`#475569` / `#64748B`), soft zebra rows (`#F1F5F9`).
- **10% Focal Brand & Semantic Meaning:** One brand accent + reserved semantic hues (`Positive`, `Warning`, `Negative`, `Info`).

---

## 2. Ten Production Industry HEX Palettes

| # | Palette Name | Best Sector | Canvas / Card | Sidebar / Header | Primary Accent | Secondary / Highlight | Zebra / Border |
| :-: | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| 1 | **Executive Emerald** | Excel OS, General Corporate | `#F8FAFC` / `#FFFFFF` | `#0F172A` | `#0F766E` | `#1D4ED8` | `#F1F5F9` / `#CBD5E1` |
| 2 | **Corporate Navy** | Consulting, Board Packs | `#F8FAFC` / `#FFFFFF` | `#0B1F3A` | `#1D4ED8` | `#0EA5E9` | `#EFF6FF` / `#CBD5E1` |
| 3 | **Wall Street Slate** | IB / PE / 3-Statement / DCF | `#FFFFFF` / `#FFFFFF` | `#1E293B` | `#0F4C81` | `#475569` | `#F1F5F9` / `#CBD5E1` |
| 4 | **FinTech Indigo** | SaaS, Billing, Subscriptions | `#F8FAFC` / `#FFFFFF` | `#1E1B4B` | `#4338CA` | `#0D9488` | `#EEF2FF` / `#C7D2FE` |
| 5 | **Healthcare Teal** | Clinics, Pharma, Labs | `#F0FDFA` / `#FFFFFF` | `#134E4A` | `#0D9488` | `#2563EB` | `#ECFDF5` / `#99F6E4` |
| 6 | **Contracting Amber** | Construction, Engineering | `#FAFAF9` / `#FFFFFF` | `#1C1917` | `#B45309` | `#0369A1` | `#FEF3C7` / `#D6D3D1` |
| 7 | **Retail & POS Coral** | Retail, E-Commerce, F&B | `#FFFBF5` / `#FFFFFF` | `#1F2937` | `#C2410C` | `#0F766E` | `#FFEDD5` / `#E5E7EB` |
| 8 | **Luxury Charcoal Gold** | Real Estate, Private Office | `#F8FAFC` / `#FFFFFF` | `#18181B` | `#92400E` | `#334155` | `#F4F4F5` / `#D4D4D8` |
| 9 | **High-Contrast A11y** | Low-Vision / Public Audits | `#FFFFFF` / `#FFFFFF` | `#000000` | `#005A9C` | `#B00020` | `#F3F4F6` / `#6B7280` |
| 10 | **Dark Cockpit (Opt-In)** | Live Trading / NOC Walls | `#0B1120` / `#111827` | `#020617` | `#14B8A6` | `#60A5FA` | `#1E293B` / `#334155` |

---

## 3. Institutional Financial Modeling Font-Color Code

| Cell Role | Font Hex | Optional Soft Fill | Example |
| :--- | :--- | :--- | :--- |
| **Hardcoded Editable Input** | `#0000FF` or `#1D4ED8` | `#EFF6FF` (`#93C5FD` border) | Tax rate `15%`, unit price `1,200` |
| **Same-Sheet Formula** | `#000000` or `#0F172A` | None / row fill | `=SUM(C7:C12)` |
| **Cross-Sheet Link** | `#008000` or `#047857` | None | `=Summary_3D!G14` |
| **External Workbook / API / PQ Link** | `#7E22CE` (Purple) | `#FAF5FF` | `=[Budget.xlsx]Sheet1!C5` |
| **Alert / Negative Variance / Error Flag** | `#B91C1C` | `#FEF2F2` | `OVERDUE`, `REORDER` |

---

## 4. WCAG 2.2 AA/AAA Verified Pairs & Okabe–Ito Chart Colors

| Pair | Foreground | Background | Ratio | Status |
| :--- | :--- | :--- | :---: | :---: |
| Primary Ink on White | `#0F172A` | `#FFFFFF` | `17.9:1` | AAA |
| White on Deep Navy | `#FFFFFF` | `#0F172A` | `17.9:1` | AAA |
| White on Emerald | `#FFFFFF` | `#0F766E` | `5.4:1` | AA+ |
| OK Badge (`Closed Won`) | `#047857` | `#ECFDF5` | `5.2:1` | AA+ |
| Warning Badge (`Delayed`) | `#92400E` | `#FFFBEB` | `7.1:1` | AAA |
| Error Badge (`Cancelled`) | `#991B1B` | `#FEF2F2` | `7.8:1` | AAA |
| **FAIL — Avoid!** Muted placeholder | `#94A3B8` | `#FFFFFF` | `2.6:1` | **FAIL** |

**Okabe–Ito Colorblind-Safe Chart Series (max 6 series):**
`#0072B2` (Blue) · `#E69F00` (Amber) · `#009E73` (Bluish Green) · `#D55E00` (Vermilion) · `#CC79A7` (Purple) · `#64748B` (Slate Baseline).

---

## 5. Custom 12-Slot Excel Office Theme (`xl/theme/theme1.xml`)

Save once via `Page Layout > Colors > Customize Colors > Save Current Theme (.thmx)` so **every PivotTable, Chart, Slicer, and Table Style stays automatically on-brand**:
- `dk1` `#0F172A` · `lt1` `#FFFFFF` · `dk2` `#1E293B` · `lt2` `#F1F5F9`
- `accent1` `#0F766E` · `accent2` `#1D4ED8` · `accent3` `#D97706` · `accent4` `#475569` · `accent5` `#0D9488` · `accent6` `#B91C1C`
- `hlink` `#1D4ED8` · `folHlink` `#64748B`
