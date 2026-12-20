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

### Copy-Ready `xl/theme/theme1.xml` Color Scheme Fragment
Replace `<a:clrScheme ...>...</a:clrScheme>` inside any `.xlsx`/`.xlsm` zip (`xl/theme/theme1.xml`) to rebrand an entire corporate template instantly:
```xml
<a:clrScheme name="ExecutiveEmerald">
  <a:dk1><a:srgbClr val="0F172A"/></a:dk1>
  <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
  <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
  <a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>
  <a:accent1><a:srgbClr val="0F766E"/></a:accent1>
  <a:accent2><a:srgbClr val="1D4ED8"/></a:accent2>
  <a:accent3><a:srgbClr val="D97706"/></a:accent3>
  <a:accent4><a:srgbClr val="475569"/></a:accent4>
  <a:accent5><a:srgbClr val="0D9488"/></a:accent5>
  <a:accent6><a:srgbClr val="B91C1C"/></a:accent6>
  <a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>
  <a:folHlink><a:srgbClr val="64748B"/></a:folHlink>
</a:clrScheme>
```
*(After swapping XML, keep `fontScheme` paired cleanly with `Segoe UI` / `Arial` for zero Arabic RTL fallback breakage!)*

---

## 6. Pure-Excel WCAG 2.2 Contrast Ratio Calculator Formula

Audit ANY foreground/background HEX pair directly inside Excel (**no Python or web tool required!**). With foreground hex in `A2` (e.g. `#FFFFFF`) and background hex in `B2` (e.g. `#0F766E`), paste this formula in `C2`:
```excel
=LET(
  fg, SUBSTITUTE(TRIM(A2),"#",""),
  bg, SUBSTITUTE(TRIM(B2),"#",""),
  lum, LAMBDA(h,
    LET(
      r, HEX2DEC(MID(h,1,2))/255,
      g, HEX2DEC(MID(h,3,2))/255,
      b, HEX2DEC(MID(h,5,2))/255,
      lin, LAMBDA(c, IF(c<=0.03928, c/12.92, ((c+0.055)/1.055)^2.4)),
      0.2126*lin(r) + 0.7152*lin(g) + 0.0722*lin(b)
    )
  ),
  l1, MAX(lum(fg), lum(bg)),
  l2, MIN(lum(fg), lum(bg)),
  ROUND((l1 + 0.05) / (l2 + 0.05), 2)
)
```
Pass/Fail badge in `D2`: `=IF(C2>=7,"AAA (≥7:1)",IF(C2>=4.5,"AA Pass (≥4.5:1)",IF(C2>=3,"AA Large Only","FAIL — Fix!")))`

---

## 7. Multi-Series Colorblind-Safe Sets (Beyond Single Palette)

| Chart Type | Safe Series Sequence (Ordered High → Low Luminance Contrast) |
| :--- | :--- |
| **3-Channel Sales (Cash / Bank / Credit)** | `#185C37` (Emerald) · `#0284C7` (Sky Blue) · `#D97706` (Amber) |
| **Actual vs Budget vs Prior Year** | `#0F172A` (Actual Bold) · `#0284C7` (Budget) · `#94A3B8` (Prior Year Muted) |
| **Variance Waterfall (Start / Up / Down / End)** | `#334155` (Total) · `#009E73` (Favorable) · `#D55E00` (Unfavorable) · `#0F172A` (Net) |
| **5-Category Stacked Bar** | `#0072B2` · `#009E73` · `#E69F00` · `#CC79A7` · `#64748B` |

*(Never pair pure red `#FF0000` with pure green `#00FF00` — indistinguishable to `~8%` of male viewers with deuteranopia/protanopia!)*
