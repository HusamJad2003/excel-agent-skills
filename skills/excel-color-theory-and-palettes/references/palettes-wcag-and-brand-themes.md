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

---

## 8. Dark-Mode Cockpit Accessibility Pairs (Verified WCAG 2.2)

Dark Executive / NOC / Live Trading workbooks (`#0B1120` canvas, `#111827` cards) demand **separate luminance math** from daylight sheets — never invert light pastels blindly or leave `#000000` borders/text on dark fills.

| Role / Element | Foreground Hex | Background Hex | Ratio (Verified) | Status | Notes |
| :--- | :---: | :---: | :---: | :---: | :--- |
| Primary Heading / KPI Value | `#F8FAFC` | `#0B1120` | `18.0:1` | AAA | Crisp slate-white, zero halation glare |
| Card Title / Body Text | `#E2E8F0` | `#111827` | `14.4:1` | AAA | Primary reading ink on elevated dark card |
| Muted Label / Subtitle | `#94A3B8` | `#111827` | `6.9:1` | AA+ | Safe minimum for captions & axis ticks |
| Brand Accent Text (`Teal`) | `#2DD4BF` | `#111827` | `9.5:1` | AAA | Links, active sidebar bar, primary KPI |
| Secondary Accent (`Sky`) | `#60A5FA` | `#111827` | `7.0:1` | AAA | Editable input cues & forecast line |
| Positive / OK Pill | `#6EE7B7` | `#064E3B` | `6.4:1` | AA+ | `BALANCED`, `OK`, favorable variance |
| Warning / Low-Stock Pill | `#FDE68A` | `#78350F` | `7.3:1` | AAA | `REORDER`, `DUE SOON`, pending approval |
| Critical / Overdue Pill | `#FECACA` | `#7F1D1D` | `6.9:1` | AA+ | `OVERDUE`, `EXPIRED`, error flag |
| Primary Button (Dark Ink) | `#0B1120` | `#14B8A6` | `7.6:1` | AAA | **Use dark ink** on bright teal buttons — white fails AA! |
| **FAIL — Avoid!** White on Teal | `#FFFFFF` | `#14B8A6` | `2.5:1` | **FAIL** | Swap button text to `#0B1120` or darken fill to `#0F766E` |
| **FAIL — Avoid!** Dim Border Ink | `#475569` | `#0B1120` | `2.5:1` | **FAIL** | Hairline borders only (`#1E293B`/`#334155`), never readable text |

### Dark-Mode Chart & Print Guardrails
- **Gridlines & Hairlines:** Set chart major gridlines to `#1E293B` (solid `0.5 pt`) or remove entirely and use direct data labels in `#E2E8F0`.
- **Series Distinction:** Pair `#14B8A6` (Actual) + `#60A5FA` (Budget) + `#64748B` (Prior Year) + `#FBBF24` (Alert/Target) — all distinct under deuteranopia on `#111827` cards.
- **No Glowing Neon Borders:** Avoid pure `#00FFFF` / `#FF00FF` outlines or heavy Excel outer glows; separate dark cards via `#111827` fill on `#0B1120` canvas + crisp `0.5 pt` `#334155` borders.
- **Print-Safe Escape Hatch:** Dark cockpits burn toner and reduce readability on paper! Always apply `Page Setup > Sheet > Black and white` **or** keep a dedicated light `Print_Report` summary tab linked to the same KPIs before exporting `A4`/`Letter` PDFs.

---

## 9. Automated Corporate Rebranding (`apply_corporate_theme_xml.py`)

Instead of manually repainting dozens of tables, PivotTables, charts, and slicers, swap the 12-slot `<a:clrScheme>` inside `xl/theme/theme1.xml` programmatically using the tested standard-library template **[`../../../templates/python/apply_corporate_theme_xml.py`](../../../templates/python/apply_corporate_theme_xml.py)** (preserves `fontScheme`, `fmtScheme`, `vbaProject.bin`, charts, slicers & PivotTables untouched, and runs `zipfile.testzip()` + XML validation before replacing the file):

```bash
# Built-in industry preset (executive_emerald, corporate_navy, wall_street_slate, dark_cockpit, okabe_ito_a11y)
python templates/python/apply_corporate_theme_xml.py Input.xlsx Rebranded.xlsx --preset corporate_navy

# Custom client brand overrides
python templates/python/apply_corporate_theme_xml.py AppShell.xlsm ClientApp.xlsm --name "ClientBrand" --accent1 "#005A9C" --accent2 "#0F766E"

# Full JSON config file overriding name + any subset of the 12 slots
python templates/python/apply_corporate_theme_xml.py Template.xlsx Branded.xlsx --colors-json brand_theme.json
```

**Rebranding Checklist:**
1. Verify all `12` slots (`dk1`, `lt1`, `dk2`, `lt2`, `accent1–accent6`, `hlink`, `folHlink`) are valid 6-digit hex strings.
2. Remember: cells styled with **direct RGB fills** (`fill.start_color = "FF185C37"`) ignore theme XML swaps — bind Table Styles, Chart Series, and Shapes to **Theme Colors** when building reusable corporate templates!
3. Run the Section 6 Excel WCAG contrast check on `dk1/lt1`, `dk2/lt2`, and `lt1/accent1` after every rebrand.
4. Preserve `<a:fontScheme>` pairing (`Segoe UI` / `Arial`) so Arabic RTL shaping never breaks.
