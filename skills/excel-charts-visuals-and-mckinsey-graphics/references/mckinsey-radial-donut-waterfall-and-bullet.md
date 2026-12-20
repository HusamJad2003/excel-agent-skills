# McKinsey Radial Bar, KPI Donut, Financial Waterfall, Bullet & Speedometer Gauge

Copy-ready consulting chart specifications preserving 100% of prior Excel chart craft plus dynamic titles, Okabe-Ito colorblind-safe series, Bullet charts, and semi-circle Speedometer Gauges.

---

## 1. Core Excel Chart Mechanics, Dynamic Titles & Accessible Palettes

**Sources:** *Excel Charts and Graphs Tutorial* (Kevin Stratvert); *Excel Quick and Simple Charts Tutorial* (Technology for Teachers and Students); `IDEA-0346` (NB1).

- **Instant Chart:** Select table/Pivot -> **`Alt + F1`** (embedded) or **`F11`** (chart sheet).
- **Hide Gridlines:** **`Alt + W + V + G`** (`View > Gridlines`).
- **Swap Grouping:** **`Chart Design > Switch Row/Column`**.
- **Percent-of-Total Bar Axis:** `Format Axis > Bounds > Minimum = 0.0`, **`Maximum = 1.0`** (`100%`).
- **Dynamic Formula-Driven Chart Title:**
  1. Build a title cell (e.g., `B1`): `="Q4 Revenue by Region — Total: " & TEXT(SUM(C2:C6), "$#,##0") & " (▲ +14.2% YoY)"`.
  2. Click the Chart Title **border** (do NOT select inside text!).
  3. Click the **Formula Bar**, type **`=Sheet1!$B$1`**, press **`Enter`**. Updates live with Slicers!
- **Save Reusable Style:** Right-click formatted chart -> **`Save as Template...`** (saves `.crtx` for one-click reuse across workbooks!).

### 1.1 Okabe-Ito Colorblind-Safe Chart Series Palette (Consulting Default)
Use **Neutral Gray (`#94A3B8`) + 1 Brand Accent (`#185C37` Excel Green)** for single-highlight charts, or **Okabe-Ito** when plotting multiple distinct series:

| Role / Series | Color Name | Hex |
| :--- | :--- | :--- |
| Series 1 (Primary Highlight) | Deep Blue | `#0072B2` |
| Series 2 (Alert / Comparison) | Vermilion / Orange | `#D55E00` |
| Series 3 (Positive / Actual) | Bluish Green | `#009E73` |
| Series 4 (Secondary Accent) | Amber / Orange | `#E69F00` |
| Series 5 (Context Light) | Sky Blue | `#56B4E9` |
| Series 6 (Category Alt) | Reddish Purple | `#CC79A7` |
| Neutral Context / Prior Year | Slate Gray | `#94A3B8` |
| Gridline / Hairline Divider | Cool Gray | `#E2E8F0` |

> **NEVER** encode Profit vs Loss solely in pure red `#FF0000` vs pure green `#00FF00` — unreadable for ~8% of male executives (deuteranopia)! Pair **Bluish Green (`#009E73`) / Blue (`#0072B2`)** with **Vermilion (`#D55E00`)** AND `▲`/`▼` glyphs.

---

## 2. KPI Donut Chart Specifications (`IDEA-0346`)

- **Dimensions:** **`3" × 3"`** (`Shape Format > Size`)
- **Donut Hole Size:** **`70%`** (`Format Data Series > Doughnut Hole Size`)
- **Container Styling:** **`No Fill`**, **`No Line`** (blends cleanly over dashboard card background!)
- **Helper Pair:** Row 1 = `Actual %` (e.g., `78%`, **`180°` gradient fill** or solid accent `#185C37`); Row 2 = `=1 - Actual` (`22%`, light track `#E2E8F0`, `No Line`).
- **Center KPI Callout:** Insert Text Box -> click border -> Formula Bar `=C2` (exact formatted `%`!), center horizontally & vertically inside the `70%` hole, **No Fill / No Outline**.
- **Angle Start:** `Angle of first slice = 0°` (starts cleanly at 12 o'clock!).

---

## 3. McKinsey Radial Bar Charts (Both Documented Recipes!)

**Source:** *Make Impressive McKinsey Visuals in Excel!* (Kenji Explains — `IDEA-0346`, NB1 AR 3.3).

### Method A — Multi-Ring Hidden Doughnut Chart
1. Hide gridlines: **`Alt + W + V + G`**.
2. Setup 3-column table (`Category` | `Actual %` | `Remaining`):
   ```excel
   Remaining = 100 - B2     // or = 1 - B2 if formatted as %
   ```
   *(Example: `Q4 Target 88% | 12%`, `Q3 72% | 28%`, `Q2 64% | 36%`, `Q1 51% | 49%`.)*
3. Select table -> **`Insert > Charts > Pie > Doughnut`**.
4. **Delete Title and Legend** (replace with left-aligned `=CellRef` callout labels next to each arc!).
5. Click each ring's **helper (`Remaining`) slice** -> **`Format Data Point > Fill > No Fill`**, **`Border > No Line`** — leaving only crisp concentric arcs!
   - *(Optional subtle track: fill helper slices with `#F1F5F9` instead of `No Fill`.)*
6. **NEVER** skip the `=100 - [Original %]` helper column — without it, Excel stretches every single ring to `100%` of the circle!

### Method B — Reversed-Axis Horizontal Bar Ring Specs (`IDEA-0346`)
- Remove gridlines (`Alt + W + V + G`).
- Format Category Axis: check **`Categories in reverse order`** (or Value Axis **`Values in reverse order`** for RTL/radial layouts).
- Set Value Axis **`Maximum = 100`**.
- Set **`Gap Width = 50%`**.
- Attach dynamic **text boxes linked to cells** (`=CellRef`) and **rotated bracket shapes** for crisp `100%` benchmark callouts.

---

## 4. Financial Waterfall Chart (PivotChart Limitation Workaround — `IDEA-0370`)

**Source:** *How to create modern Excel dashboards for financial models* (EverydayExcel).
- **Use Case:** P&L Bridge (`Revenue` -> `COGS` -> **`Gross Profit`** -> `Overheads` -> **`EBITDA`**).
- **Hard Limitation:** **Excel PivotCharts cannot natively display Waterfall charts!**
- **Clean Workaround:**
  1. Keep filtered PivotTable totals (`Year`, `Product`, `Customer` slicers) on the **`KPIs`** tab.
  2. Build a small **fixed staging range** directly beside it using plain cell refs (`=B5`, `=-B6`, `=B5-B6`, ... — remember `Generate GetPivotData` OFF!).
  3. Select staging range -> **`Insert > Waterfall`**!
  4. **Right-click subtotal bars** (`Gross Profit`, `EBITDA`, `Net Income`) -> **`Set as Total`** so they drop cleanly to baseline `0`!
  5. Color **Increase** `#009E73`, **Decrease** `#D55E00`, **Total** `#0F172A` (Navy), hide `Connector Lines` if cluttered, add direct data labels (`Outside End`).

---

## 5. Bullet Chart (Actual vs Target + Qualitative Performance Bands)

Compact Stephen Few executive KPI alternative to gauges:

**Data Setup (single row per KPI, e.g., `Sales = 82`, `Target = 90`, `Max = 120`):**
- Bands (`100%` height stacked background bars): `Poor = 60`, `Satisfactory = 30` (60→90), `Good = 30` (90→120).
- `Actual = 82` (clustered bar overlaid on **Secondary Axis**!).
- `Target = 90` (XY Scatter or Error Bar marker!).

**Build Steps:**
1. Select `Poor`, `Satisfactory`, `Good`, `Actual`, `Target` -> **`Insert > Clustered Bar`**.
2. **`Change Chart Type > Combo`** (switch `Poor/Satisfactory/Good` to **`Stacked Bar`** on Primary Axis; `Actual` to **`Clustered Bar`** on **Secondary Axis**; `Target` to **`Scatter`** or line marker!).
3. Lock **BOTH** Primary & Secondary Horizontal Axes to **`Minimum = 0`**, **`Maximum = 120`**!
4. Color bands light→mid→pale gray (`#CBD5E1`, `#E2E8F0`, `#F1F5F9`), `Actual` bold Navy/Accent (`#0F172A`) with **`Gap Width = 250%`** (slim centered bar!), and `Target` thick dark tick (`#D55E00` vertical line/dash).
5. Hide Secondary Axis numbers once bounds match!

---

## 6. Speedometer / Semi-Circle Gauge Chart (`180°` Doughnut + Needle)

### Helper Tables
| Ring Slice | Value | Fill |
| :--- | :--- | :--- |
| Red / Low | `40` | `#D55E00` |
| Amber / Mid | `35` | `#E69F00` |
| Green / High | `25` | `#009E73` |
| **Bottom Hidden Half** | **`=SUM(40,35,25)` (`100`)** | **`No Fill` / `No Line`** |

| Needle Slice *(Pie overlay on Secondary Axis!)* | Value | Fill |
| :--- | :--- | :--- |
| Before Needle | `=C2` *(KPI 0–100)* | `No Fill` |
| **Needle Pointer** | **`1`** *(thin 1% slice!)* | **`#0F172A`** *(black/navy)* |
| After Needle | `=200 - C2 - 1` | `No Fill` |

### Build Steps
1. Select Ring Table -> **`Insert > Doughnut`** -> **`Angle of first slice = 270°`** (puts the `100` hidden slice cleanly on the bottom half!) -> set `No Fill` on the `100` slice, `Doughnut Hole Size = 60%`.
2. Right-click chart -> **`Select Data > Add`** -> add Needle series (`Before`, `Pointer`, `After`) -> **`Change Chart Type > Combo`** -> set **Needle** series to **`Pie`** on **Secondary Axis**!
3. Click the **Pie** needle series -> **`Angle of first slice = 270°`** -> set `No Fill` on `Before` and `After`, solid `#0F172A` on the `1`-width pointer slice!
4. Add `=C2` formatted center label inside a `No Fill / No Outline` textbox at the bottom center of the arc!
*(Alternative crisp needle: XY Scatter arrow using `x = r * COS(PI()*(1 - Pct))`, `y = r * SIN(PI()*(1 - Pct))` for razor-sharp pointer angles!)*

---

## 6. Video-Mined Visual Polish, Rounded Pictogram Bars & Gauge Warnings (`v1.5`)

*Distilled from Leila Gharani's [`8g9DK5noi1s`](https://www.youtube.com/watch?v=8g9DK5noi1s) (`1.33M` views, 14 chapters) & [`DAU0qqh_I-A`](https://www.youtube.com/watch?v=DAU0qqh_I-A) (`1.24M` views), Kevin Stratvert [`eHtZrIb0oWY`](https://www.youtube.com/watch?v=eHtZrIb0oWY) (`1.57M` views, 21 chapters), and MyOnlineTrainingHub [`-uONzlicrnU`](https://www.youtube.com/watch?v=-uONzlicrnU) (Gauge critique).*

### 6.1 Dynamic Rounded Pictogram Bar Chart (`8g9DK5noi1s`)
1. Build helper table: `Category | Actual | MaxTarget (100%) | IconX (=Actual) | IconY (row index)`.
2. Insert **Clustered Bar** (`Overlap = 100%`, `Gap Width = 70%`) with `MaxTarget` (`#F1F5F9` track) behind `Actual`.
3. Draw a **Rounded Rectangle** (`Insert > Shapes`), fill with brand accent `#0F766E`, `No Outline`, **`Ctrl+C`**, select the `Actual` bar series, **`Ctrl+V`** (renders crisp rounded ends!).
4. Add `IconX / IconY` as an **XY Scatter** series on Secondary Axis (`Max = 100%` locked!), paste an SVG icon onto each point marker so icons ride dynamically with live values!
5. Put Category/Value data label at **`Inside Base`** (`#FFFFFF` bold) for zero edge clipping.

### 6.2 Five Instant Chart Hygiene Rules (`eHtZrIb0oWY` + `DAU0qqh_I-A`)
- **NEVER include `Total` rows/columns** inside a chart's source range (doubles the scale and crushes real monthly bars!).
- Press **`Alt + F1`** for an instant embedded chart; **`F11`** for a standalone Chart Sheet; right-click > **`Save as Template`** to reuse corporate styling in 1 click.
- Always check **`Categories in reverse order`** on horizontal bar charts (keeps #1 at the top, or mirrors RTL timelines!).
- **Negative-Bar Rule (empirically verified):** Whenever ANY value `< 0`, set `Axes(xlCategory).TickLabelPosition = xlLow` (`-4134`) so labels sit **below** the lowest bar instead of colliding straight across red bars!
- **Compact Dashboard Doughnut Rule:** Set `DoughnutHoleSize = 38–50%` (smaller `38–42%` inside compact dashboard cards so white `%` labels never touch ring edges!).

### 6.3 Why You Usually Shouldn't Use Speedometer/Gauge Charts (`-uONzlicrnU`)
- Gauges waste `3×` more dashboard pixels than a **Bullet Chart** or **Horizontal Target Bar**, cannot compare `5+` KPIs side-by-side, and misrepresent scale when `0` is non-linear.
- **When to use:** Single hero boardroom slide displaying `1` headline attainment ratio (`87%`).
- **Executive replacement:** Stacked horizontal **Bullet Chart** (`Poor / Fair / Good` muted gray bands + thin dark target marker + narrow `#0F766E` actual bar) — fits `6–8` KPIs cleanly in the space of `1` speedometer!
