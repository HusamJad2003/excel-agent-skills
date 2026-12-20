# Bar Gantt, Conditional Heatmap, Sparklines, 100% Stacked Tracker, KPI Cards & RTL

Complete step-by-step specifications for project Gantt bars, Heatmaps, Sparklines, Daily Activity Trackers, in-cell progress bars, KPI Hero Cards, RTL chart mirroring, and Blender 3D export.

---

## 1. Native Bar Gantt Chart (Zero Add-Ins!)

**Table Setup:** `Task` | `Start Date` | `Duration (Days)` | `End Date (=Start+Duration)`

1. Select `Task` + `Start Date` (hold `Ctrl` to also select `Duration`).
2. **`Insert > Charts > 2-D Bar > Stacked Bar`**.
3. Click the **`Start Date`** series bars -> **`Format Data Series > Fill > No Fill`**, **`Border > No Line`** (makes Duration bars float cleanly at exact start dates!).
4. Right-click the vertical **Category Axis** (`Task` names) -> **`Format Axis > Categories in reverse order`** (puts Task 1 at the **top**!).
5. **Remove Dead Whitespace Before Project Start:**
   - Check Excel serial numbers of min Start Date & max End Date (`=INT(MIN(B2:B15))` and `=INT(MAX(D2:D15))` — e.g., `46023` to `46115`).
   - Horizontal Value Axis -> **`Bounds > Minimum`** = exact min serial, **`Maximum`** = max serial; **`Major Unit = 7`** (weekly ticks!).
6. Set **`Gap Width = 55%`**, add subtle `#E2E8F0` vertical gridlines, optional horizontal **`Today`** line via XY Scatter series (`x = TODAY()`, `y = 0..N`)!
   - **RTL Arabic Gantt:** Put Start on the right by checking **`Values in reverse order`** on the Horizontal Axis!

---

## 2. Conditional Formatting Heatmap (Matrix Visual)

Ideal for Cohort retention, Region × Month sales, or Defect × Shift density grids:
1. Select the numeric matrix (exclude row/column Grand Totals so totals don't wash out every data cell!).
2. **`Home > Conditional Formatting > Color Scales > More Rules...`**:
   - **Colorblind-safe sequential ramp (preferred!):** Lowest = `#F8FAFC` (crisp near-white) → Highest = `#0072B2` (Deep Blue) or `#185C37` (Excel Green).
   - **Diverging ramp (vs target / variance):** Lowest = `#D55E00` (Vermilion) → Midpoint `0` = `#FFFFFF` → Highest = `#009E73` (Bluish Green).
3. *(Optional pure-visual tile heatmap:)* Custom Number Format **`;;;`** hides raw numbers inside tiny square cells (set column width `3`, row height `22`) — OR keep contrast-safe numbers visible!

---

## 3. In-Cell Sparklines (Trend Context Inside Tables & KPI Cards)

1. Select destination empty cells (e.g., `G2:G15`).
2. **`Insert > Sparklines > Line`** (or **`Column`** / **`Win/Loss`** for +/- variance!).
3. **`Data Range:`** select row trends (`B2:F15`).
4. Polish immediately:
   - Check **`High Point`** (`#009E73`) & **`Low Point`** (`#D55E00`) or **`Last Point`**.
   - **CRITICAL Honesty Guard:** **`Sparkline > Axis > Vertical Axis Minimum/Maximum Value Options > Same for All Sparklines`** when comparing magnitudes across rows! *(Keep `Automatic` only if showing independent normalized shape per row — and footnote it!)*
   - Set line weight **`1.25 pt`**, remove bright rainbow colors.

---

## 4. Daily Activity Tracker + `100% Stacked Bar` Progress Chart (`IDEA-0061`)

**Source:** *How to Make a Daily Activity Tracker in Excel* (Spreadsheet Life).
1. **Dropdown Lists:**
   - **Priority column:** `Data > Data Validation > Allow: List` -> `High, Medium, Low`.
   - **Status column:** `Allow: List` -> reference **`=$B$2:$B$4`** (`Planned`, `In Work`, `Done`).
2. **Conditional Auto-Coloring:** `Home > Conditional Formatting > New Rule > Format only cells that contain > Equal to` (`High` = light red fill, `Done` = light green fill).
3. **Live `COUNTIF` Summaries (`C2:C4`, BLUE Font!):**
   ```excel
   =COUNTIF(StatusCol, B2)
   ```
   Format formula summary cells in **blue font** so teammates never overwrite formulas!
4. **Unified `100% Stacked Bar` Progress Chart:**
   - Select **`B2:C4`** -> **`Insert > Bar > 100% Stacked Bar`**.
   - Right-click chart -> **`Select Data > Switch Row/Column`** *(MANDATORY — otherwise Excel draws 3 separate bars instead of 1 unified bar!)*.
   - Series order & colors: **`Done`** (`#009E73`), **`In Work`** (`#E69F00` / light amber), **`Planned`** (`#CBD5E1` / light gray).
5. **Polish & Align:**
   - **`Format Data Series > Gap Width: 0%`**.
   - Delete chart **axes** and **chart title**.
   - Snap flush to table border via **`Format > Align > Snap to Grid`**.
   - Duplicate tab for new week/sprint via `Right-click tab > Move or Copy`.

---

## 5. In-Cell Progress Tracking Bars (`Data Bars` & `REPT` — `IDEA-0346`, `IDEA-0437`, `IDEA-0144`)

- **Option A — Conditional Formatting `Data Bars`:** Select `%` range -> **`Home > Conditional Formatting > Data Bars > Solid Fill`** -> `More Rules...` -> lock **`Minimum: Number 0`**, **`Maximum: Number 1`** *(otherwise highest row at `40%` wrongly draws as a 100% full bar!)*.
- **Option B — Formula-Driven `REPT` Inline Bar (Unicode Block Characters):**
  *(Note: Source `IDEA-0346` mentioned `REPT` progress bars without exact parameters; this standard Unicode formula works natively without special fonts like `Playbill`!)*
  ```excel
  =REPT(UNICHAR(9608), ROUND(MIN(MAX(C2,0),1)*10, 0)) & REPT(UNICHAR(9617), 10 - ROUND(MIN(MAX(C2,0),1)*10, 0)) & " " & TEXT(C2, "0%")
  ```
  - `9608` = `█` (filled block), `9617` = `░` (light track) → `███████░░░ 70%`. Color text `#185C37` (font `Consolas` or `Segoe UI` for even block widths).

---

## 6. Executive KPI Hero Card Anatomy

Every KPI card on a light executive canvas (`#F8FAFC`) uses **4 clean layers**:
1. **Card Frame:** `#FFFFFF` rounded rectangle (or styled cell block), subtle `1 px` border `#E2E8F0` (`No Outline` if using **`60%` glass-style overlay transparency** per `IDEA-0070` — keep transparency identical across ALL cards!), thin `3 px` top accent bar `#185C37`.
2. **Label (Top, `9–10 pt`, `#64748B`, Uppercase):** e.g., `TOTAL REVENUE` (linked or static).
3. **Hero Metric (Middle, `24–28 pt` Bold, `#0F172A`, tabular digits):** Formula-linked textbox `=KPIs!$C$4` (never hardcoded!).
4. **Delta Badge + Optional Sparkline (Bottom, `9–10 pt`):** e.g., `▲ +12.4% vs LY` (`#009E73` positive / `#D55E00` negative) + mini column/line sparkline tucked at bottom right.

---

## 7. Arabic / RTL Chart Mirroring Checklist
- Set worksheet `Page Layout > Sheet Right-to-Left`.
- Reverse chronological horizontal axes: **`Format Axis > Categories in reverse order`** (so Jan/2023 starts on the **RIGHT** and flows left!).
- Move Y-axis values to the right edge (`Axis Labels > High` or `Vertical axis crosses > At maximum category`).
- Verify mixed BiDi labels isolate English codes/percentages cleanly (`Q4: +14.2%`).
- Check Excel chart titles use RTL-capable fonts (`Segoe UI`, `Cairo`, `Tahoma`, `Arial`) — zero garbled boxes.

---

## 8. Cross-Tool Visual Export Note: Excel → Blender 3D Animated Line Graph (`IDEA-0217`)
**Preserved Source Craft:** *5 Minutes Blender* workflow:
1. Clean `.xlsx` with header row (e.g., **Column 2 = Months**, **Column 3 = Sales**).
2. Blender: delete default `Cube` -> `Text Editor > New` -> run one-time Excel-reader setup script (check System Console).
3. Run animation script pointing to `.xlsx` path with **data column = `3`**, **month column = `2`** *(MUST update indices when `.xlsx` layout differs!)*.
4. Switch to `Rendered View` with HDRI lighting (world opacity OFF for dark studio backdrop). *(Source export did not include the Python script text itself.)*
