# Micro-UX Interactions, Camera Tool, Checkbox/Radio Controls & Live PowerPoint Links

Tactile, web-app-like micro-UX patterns inside pure Excel (zero/minimal VBA!): tabbed worksheet switchers with active pills, dynamic `▲/▼` delta arrows, inline bars & traffic lights, **Camera Tool** live pictures, Checkbox/Radio trackers, and live **Excel → PowerPoint** linked charts.

---

## 1. Tabbed Worksheet Switchers & Active-Pill Highlighting

Build interactive **"Overview | Sales | Operations | Finance"** pill bars directly inside a dashboard sheet (switches visible chart/table view **on the same canvas** with zero page reloads!):

### Pure-Formula Active-Pill Pattern (Zero VBA — Paired with Data Validation or Option Buttons!)
1. Reserve a hidden/control cell, e.g., `KPIs!$B$1` holding the active view index (`1`, `2`, `3`, `4`).
2. Create 4 adjacent pill cells (`D3:G3`): `Overview` | `Sales` | `Ops` | `Finance`.
3. Pair with **Form Control Option Buttons** (Section 5) all linked to `KPIs!$B$1` (or click-selection macro — or one-row Slicer camouflaged horizontally!).
4. Apply **Conditional Formatting > New Rule > Use a formula**:
   - On pill `D3` (Index `1`): `=KPIs!$B$1=1` -> Fill `#185C37`, Bold White Font.
   - Repeat for `=2`, `=3`, `=4` (unselected pills stay `#F1F5F9` with `#334155` text).
5. Feed the chart/KPI table from `SWITCH(KPIs!$B$1, 1, tblOverview[Val], 2, tblSales[Val], ...)` or `CHOOSE(KPIs!$B$1, ...)`. Clicking any tab flips pills **AND** live charts instantaneously!

---

## 2. Dynamic KPI Delta Arrows (`▲` / `▼` / `—`) & Colorblind-Safe Styling

### 2.1 Custom Number Format (Zero Extra Formula Text — Stays True Numeric!)
Apply **`Ctrl + 1 > Number > Custom`**:
```text
[Color10]"▲ "+0.0%;"▼ "-0.0%;"— "0.0%
```
- Positive (`+0.124`) → green **`▲ +12.4%`**
- Negative (`-0.048`) → red? *(Better accessibility for colorblind readers: apply Conditional Formatting using Bluish Green `#009E73` vs Vermilion `#D55E00` instead of built-in `[Red]`/`[Green]`!)*
- Currency Delta Format: `"▲ "+$#,##0;"▼ "-$#,##0;"— "$0`
- Pure-ASCII formula alternative (when combining label + number in a textbox):
  ```excel
  =LET(d, (Curr-Prev)/ABS(Prev), IF(d>0, UNICHAR(9650)&" +", IF(d<0, UNICHAR(9660)&" ", "— ")) & TEXT(d, "0.0%") & " vs LY")
  ```
  - `UNICHAR(9650)` = **`▲`** · `UNICHAR(9660)` = **`▼`** · `UNICHAR(9679)` = **`●`** (dot indicator!).

---

## 3. Inline Progress Bars & Traffic-Light Status Dots

- **Traffic-Light RAG (`Red / Amber / Green`) Indicators:**
  - **Method A (Icon Sets):** `Home > Conditional Formatting > Icon Sets > 3 Traffic Lights` -> `Manage Rules > Edit Rule` -> set `Type: Number` (NOT Percent!), e.g., Green `>= 0.90`, Amber `>= 0.75`, Red `< 0.75`. *(Check **`Show Icon Only`** if pairing beside a crisp label!)*
  - **Method B (Formula Status Dot — Crisp Vector Print!):**
    ```excel
    =IF(C2>=0.9, UNICHAR(9679)&" On Track", IF(C2>=0.75, UNICHAR(9679)&" At Risk", UNICHAR(9679)&" Behind"))
    ```
    Color font conditionally: `#009E73` (On Track), `#E69F00` (At Risk), `#D55E00` (Behind).
- **Inline Mini Progress Bar:** Pair `Data Bars` (`Min=0`, `Max=1`) OR `REPT(UNICHAR(9608), ...)` (see `excel-charts-visuals-and-mckinsey-graphics`).
- **Boolean Check / Cross Pill:** `=IF(D2=TRUE, UNICHAR(10004)&" Done", UNICHAR(9675)&" Open")` (`✔` / `○`).

---

## 4. Camera Tool — Live Linked Dashboard Pictures & Dynamic View Switcher

The hidden superpower for placing **different-column-width** tables, mini-scorecards, or **dynamic charts** onto one crisp pixel-perfect Dashboard!

### 4.1 Add Camera Tool to Quick Access Toolbar (QAT)
1. Click the small dropdown at the top-left QAT -> **`More Commands...`**.
2. **`Choose commands from:`** -> **`Commands Not in the Ribbon`**.
3. Select **`Camera`** -> **`Add >>`** -> **`OK`** (appears as a camera icon in QAT!).

### 4.2 Create a Live Linked Picture
1. Select any source range on **`KPIs`** (e.g., `B3:F12`).
2. Click the **Camera** icon -> click anywhere on **`Dashboard`**.
3. Excel creates a **floating live image** that updates instantly whenever source numbers, colors, or Conditional Formatting change! Set `Format Picture > Line > No Line` and drag to resize cleanly. *(Alternative without QAT: `Copy` range -> `Home > Paste > Other Paste Options > Linked Picture`!)*

### 4.3 Dynamic Image / Table Swapper (Zero-VBA View Toggle!)
1. Put `View1` (`KPIs!$B$2:$G$10`) and `View2` (`KPIs!$B$14:$G$22`) in Named Ranges.
2. Create a Named Formula **`ActiveSnapshot`** via **`Formulas > Name Manager > New`**:
   ```excel
   =IF(KPIs!$B$1=1, KPIs!$B$2:$G$10, KPIs!$B$14:$G$22)
   ```
   *(Or `=INDEX((Range1, Range2, Range3), 1, 1, KPIs!$B$1)` / `INDIRECT(...)` — prefer `IF`/`CHOOSE` because `INDIRECT` is volatile!)*
3. Click the Camera Tool linked picture -> click **Formula Bar** -> change `=KPIs!$B$2:$G$10` to **`=ActiveSnapshot`** -> **`Enter`**! Switching `KPIs!$B$1` swaps the **entire formatted view live**!
- **Performance Guard:** Limit to `3–6` Camera Tool pictures per sheet (too many slows Excel scrolling/redraws).

---

## 5. Checkbox & Radio (`Option Button`) Trackers

### 5.1 Modern Excel 365 Native Checkboxes (Preferred — Fast, Accessible!)
1. Select target column -> **`Insert > Cell Controls > Checkbox`** *(available in current M365)*.
2. Underlying cell value is pure native **`TRUE` / `FALSE`** — zero floating objects to drift when rows sort!
3. Live **`% Complete`** KPI:
   ```excel
   =COUNTIF(tblTasks[Done], TRUE) / MAX(1, COUNTA(tblTasks[Task]))
   ```
4. Conditional strikethrough row: `Home > Conditional Formatting > New Rule > Use a formula` -> `=$D2=TRUE` -> light-green fill + gray font + strikethrough!

### 5.2 Legacy Form Control Checkboxes & Option Buttons (Works in Excel 2016–365!)
**Source:** *Chester Tugwell* (`3-presentation-and-data-skills.md`).
- **Check Box:** Enable `Developer` tab -> **`Developer > Insert > Form Controls > Check Box`** -> delete label text -> resize -> right-click -> **`Format Control > Control > Cell link`** -> drag cell fill handle down *(manual cell-link update per row needed — or batch-link with a 5-line VBA helper)*.
- **Radio / Option Button (Mutually Exclusive View Selector):**
  1. Insert **`Group Box`** (optional visual grouping — **mandatory** if placing 2 independent radio groups on the same sheet!).
  2. Insert `Option Button` 1, 2, 3 inside the Group Box.
  3. Right-click Option 1 -> **`Format Control > Cell link`** -> **`KPIs!$B$1`** (all buttons in the same group automatically share this link and write **`1`, `2`, `3`**!).

---

## 6. Live Excel-to-PowerPoint Linked Charts & Tables (`IDEA-0347`)

**Source:** *How to Link Excel to PowerPoint | Excel to PPT* (Kevin Stratvert).

### 6.1 Choose the Right Paste Mode
| Asset | Copy From Excel (`Ctrl+C`) -> Paste in PowerPoint | Behavior |
| :--- | :--- | :--- |
| **Native Linked Chart** *(Recommended!)* | `Home > Paste` dropdown -> **`Use Destination Theme & Link Data`** *(or **`Keep Source Formatting & Link Data`**)* | Vector-sharp native PPT chart inheriting deck fonts/colors; **auto-updates** from Excel! |
| **Linked Table / Range** *(Preserved `IDEA-0347`)* | **`Home > Paste > Paste Special > Paste Link > Microsoft Excel Worksheet Object`** | Numeric updates in Excel propagate automatically into slides! |
| **One-Off Static Snapshot** | `Paste > Picture (U)` | **Zero external link** — use when sending final board decks outside your network! |

### 6.2 Link Reliability & Broken-Link Prevention Checklist
1. **Finalize Folder Path First:** Put **both** `Model.xlsx` and `Deck.pptx` in the **same permanent folder** before linking (avoid `Downloads/` or `Desktop/`!).
2. **Verify / Update Links Manually:** In PowerPoint: **`File > Info > Edit Links to Files`** (bottom right!) -> check **`Automatic`** / click **`Update Now`** / **`Change Source...`**.
3. **OneDrive / SharePoint Pitfall:** Cloud co-authoring URLs sometimes break absolute COM `Paste Link` paths — test opening the `.pptx` on a second machine, or export final snapshots as **`Picture`** / PDF before sending to external clients!
4. **Refresh Order:** Always **`Data > Refresh All`** in Excel -> **Save** (`Ctrl+S`) -> **then** open/update PowerPoint!

---

## 7. Arabic / RTL Dashboard Mirroring Checklist
- Enable **`Page Layout > Sheet Right-to-Left`** on every UI tab.
- Move Navigation Sidebar from **left (`A:B`)** to **right edge** (`Column A` is already on the right in RTL mode — verify sidebar stays on **outer right**!).
- Place Hero KPI Cards reading **Right → Left** (primary KPI on the far right!).
- Mirror horizontal charts/timelines (`Categories in reverse order`), traffic lights, and `← Back` / `Next →` directional arrows (`→` means Back in RTL!).
- Test bilingual labels (`Q4 2026: +14.2%`) and currency placement (`1,250.00 ر.س` vs `SAR 1,250.00`).

---

## 8. Video-Mined No-VBA Interactive Controls (`v1.5`)

*Distilled from Leila Gharani's [`oSTgFUiRDGI`](https://www.youtube.com/watch?v=oSTgFUiRDGI) (`641K` views, 13 chapters) & Kevin Stratvert's [`qABzZRI4mEY`](https://www.youtube.com/watch?v=qABzZRI4mEY) (`765K` views, 20 chapters).*

### 8.1 Option / Radio Button Chart Switcher (NO VBA!)
Let executives flip a single chart between **`Revenue` / `Margin` / `Units`** — or **`Top 5` / `Bottom 5` / `All`** — instantaneously:
1. Enable `Developer` tab → **`Insert > Form Controls > Group Box`** (mandatory whenever you place **2+ independent** radio-button groups on the same sheet — otherwise clicking Group B resets Group A!).
2. Insert `3` **Option Buttons** inside the Group Box; right-click the first → `Format Control > Control > Cell link = $Z$2` (returns `1`, `2`, or `3` for all buttons in that Group Box!).
3. Build a clean dynamic prep table (`Prep!B2`) driven by `SWITCH` + `FILTER` + `SORT`:
   ```excel
   =LET(
     col, SWITCH($Z$2, 1, tblSales[Revenue], 2, tblSales[Margin], 3, tblSales[Units]),
     tbl, HSTACK(tblSales[Region], col),
     SORT(FILTER(tbl, col<>0, "No data"), 2, -1)
   )
   ```
4. Point the chart at a **Dynamic Named Range** (or fixed padded range hiding `#N/A` via `IF(row="", NA(), row)` so empty rows **never plot as `0` gaps** on line/bar charts!).

### 8.2 Conditional-Visibility Form Inputs (Progressive Form UX)
Reduce clerk error rates by hiding irrelevant inputs until enabled (`qABzZRI4mEY`):
- Link an order checkbox (`☑ Include Delivery`) to cell `C8` (`TRUE`/`FALSE`).
- Use **Conditional Formatting** on the Delivery Fee / Qty cell `D8:E8`: rule `=$C$8=FALSE` → font color = background color (hides inactive prompt cleanly) + **Data Validation (`Custom`)** formula `=$C$8=TRUE` (blocks accidental typing when unchecked!).
- Display an inline prompt cell `F8`: `=IF($C$8, "Enter qty (min 1):", "")`.
- *(Always place active action buttons outside the A4/Thermal `Print_Area` or set `PrintObject = False`!)*
