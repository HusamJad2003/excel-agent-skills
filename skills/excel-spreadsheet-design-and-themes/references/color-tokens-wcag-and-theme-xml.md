# Excel 3-Tier Color Tokens, WCAG Contrast & Theme XML

Systematic design tokens for consulting-grade Excel workbooks that look like bespoke software — never default Office blue (`#4472C4`) or rainbow spreadsheets.

**Sources:** *Do's & Don'ts of Excel Spreadsheet Design (with Examples)* (Leila Gharani — `323,570` views, https://www.youtube.com/watch?v=7LjXpCcibks); *4 Hidden Excel Dashboard Design Tips for Beautiful Reports* (`568,156` views, https://www.youtube.com/watch?v=p2bFHuAR8Z0); *Microsoft Update: New Theme Colors in Microsoft Excel* (Excel Campus — `18,491` views, https://www.youtube.com/watch?v=8TcJSkPEIBQ); *Four SMART Ways to use Custom Formatting instead of Conditional Formatting* (Leila Gharani — `1,203,216` views, https://www.youtube.com/watch?v=tGY70sdpaLc).

---

## 1. The 60–30–10 Color Balance Rule

- **60% Dominant Neutral Canvas:** White `#FFFFFF` or soft slate `#F8FAFC` (low eye fatigue, prints cleanly, saves ink).
- **30% Structural Surfaces & Neutrals:** Dark sidebar `#0F172A` (or soft `#F1F5F9` rail), muted borders `#E2E8F0`, neutral gray chart baselines `#CBD5E1`, body text `#0F172A` / secondary `#64748B`.
- **10% High-Signal Focal & Semantic Accent:** One brand primary (`#185C37` Excel Green, `#0284C7` Consulting Blue, or `#9A5B32` Warm Bronze) + strict semantic status colors ONLY when meaning requires them (`Positive` `#15803D`, `Warning` `#B45309`, `Negative/Reorder` `#DC2626`).

---

## 2. Three-Tier Design Token Hierarchy

| Tier | Token Name | Default Value (Executive Green) | Purpose |
| :--- | :--- | :--- | :--- |
| **Primitive** | `slate-950 / slate-900 / slate-50` | `#020617` / `#0F172A` / `#F8FAFC` | Raw neutral ramp |
| **Primitive** | `emerald-900 / emerald-700 / emerald-50` | `#14532D` / `#185C37` / `#ECFDF5` | Raw brand ramp |
| **Semantic** | `bg.canvas` / `bg.card` / `bg.sidebar` | `#F8FAFC` / `#FFFFFF` / `#0F172A` | Layout surfaces |
| **Semantic** | `text.primary` / `text.muted` / `text.onDark` | `#0F172A` / `#64748B` / `#CBD5E1` | Readable typography |
| **Semantic** | `status.ok` / `status.warn` / `status.err` | `#166534` (bg `#DCFCE7`) / `#92400E` (bg `#FEF3C7`) / `#991B1B` (bg `#FEE2E2`) | Badges, alerts, variance |
| **Component** | `table.headerBg` / `table.zebra` / `table.rule` | `#0F172A` / `#F8FAFC` / `#E2E8F0` | Data tables & ledgers |
| **Component** | `form.inputBg` / `form.inputBorder` | `#EFF6FF` / `#93C5FD` | Unlocked operator fields |

---

## 3. WCAG 2.2 AA Contrast & Colorblind-Safe Palettes

### Verified Contrast Checks
| Pair | Foreground | Background | Ratio | WCAG Pass |
| :--- | :--- | :--- | :---: | :---: |
| Body text on white | `#0F172A` | `#FFFFFF` | `17.9:1` | AAA |
| Muted subtitle on slate | `#475569` | `#F8FAFC` | `7.2:1` | AAA |
| Sidebar text on navy | `#CBD5E1` | `#0F172A` | `11.5:1` | AAA |
| White on Excel Green | `#FFFFFF` | `#185C37` | `7.9:1` | AAA |
| Error badge text | `#991B1B` | `#FEE2E2` | `6.8:1` | AA+ |
| OK badge text | `#166534` | `#DCFCE7` | `6.4:1` | AA+ |
| **AVOID:** Light gray label | `#94A3B8` | `#FFFFFF` | `2.6:1` | **FAIL** |

### Okabe–Ito Colorblind-Safe Chart Series (Max 6 Categories)
Never rely on pure Red + Green alone (`~8%` of male executives have red-green deficiency — always pair color with **`▲/▼`**, **`OK/REORDER`**, or pattern/label!).
- Series 1 (Primary): `#0072B2` (Blue)
- Series 2 (Highlight): `#E69F00` (Amber/Orange)
- Series 3 (Teal/Profit): `#009E73` (Bluish Green)
- Series 4 (Alert): `#D55E00` (Vermilion)
- Series 5 (Secondary): `#CC79A7` (Reddish Purple)
- Series 6 (Baseline): `#64748B` (Slate Gray)

---

## 4. Custom 12-Slot Excel Theme (`Page Layout > Colors > Customize Colors`)

Apply your brand once inside Excel's Theme Engine so **every Table, Chart, Slicer, and Conditional Rule updates together** (`Page Layout > Themes > Save Current Theme...` → `.thmx`):

| Office Theme Slot | Role in Excel | Executive Green HEX |
| :--- | :--- | :--- |
| `dk1` (Text/Background Dark 1) | Primary cell text | `#0F172A` |
| `lt1` (Text/Background Light 1) | Sheet canvas | `#FFFFFF` |
| `dk2` (Text/Background Dark 2) | Headings / Dark sidebar | `#1E293B` |
| `lt2` (Text/Background Light 2) | Soft card / zebra fill | `#F1F5F9` |
| `accent1` | Primary brand / bars | `#185C37` |
| `accent2` | Secondary series | `#0284C7` |
| `accent3` | Warning / Target line | `#D97706` |
| `accent4` | Tertiary / Slate | `#475569` |
| `accent5` | Accent Teal | `#0F766E` |
| `accent6` | Alert / Variance | `#B91C1C` |
| `hlink` / `folHlink` | Hyperlinks / Visited | `#0369A1` / `#475569` |

---

## 5. Typography Scale, Script Safety & `###`-Free Padding

| Element | Size (pt) | Weight | Font (Latin + Arabic) | Row Height (pt) |
| :--- | :---: | :--- | :--- | :---: |
| Module Title (App Shell) | `18–20` | Bold | `Segoe UI` / `Aptos` / `Arial` | `28–32` |
| KPI Hero Metric | `22–28` | Bold | `Segoe UI` / `Arial` | `30–36` |
| Section Header | `11–12` | Bold | `Segoe UI` / `Arial` | `22–24` |
| Table Header (Uppercase) | `9–10` | Bold | `Segoe UI` / `Arial` | `24–26` |
| Table Body / Data Rows | `9.5–10` | Regular | `Segoe UI` / `Arial` | `18–20` |
| Micro Caption / Delta / Footer | `8–8.5` | Regular/Medium | `Segoe UI` / `Arial` | `14–16` |

- **Arabic/RTL:** `Segoe UI`, `Arial`, `Tahoma`, or `Cairo` (installed check!). Add **`+4–5` chars width buffer** and `20–24 pt` minimum body row height.
- **CJK (ZH/JA/KO):** `Microsoft YaHei` / `Yu Gothic` / `Malgun Gothic` or `Noto Sans`. Bump body row height **`+25–30%`**.
- **Indic/Thai:** `Nirmala UI` / `Leelawadee UI`. Add **`+30%` row height** so stacked marks never clip.
- **Numeric `###` Prevention:** Measure formatted string length (including `$`, `,`, `.00`, `()` negatives!) and multiply by `1.18` + `2` chars minimum!

---

## 6. High-Impact Custom Number Formats (Zero Helper Columns!)

Format syntax: `Positive ; Negative ; Zero ; Text`

| Goal | Custom Number Format Code | Displayed Example |
| :--- | :--- | :--- |
| Clean financial currency | `#,##0;(#,##0);"-"` | `1,250` · `(420)` · `-` |
| Variance with color + arrow | `[Color10]"▲ "+0.0%;[Red]"▼ "-0.0%;"— 0.0%"` | `▲ +12.4%` · `▼ -3.1%` |
| Millions / Thousands compact | `[>=1000000]$#,##0.0,,"M";[>=1000]$#,##0,"K";$#,##0` | `$2.4M` · `$840K` · `$450` |
| Units suffix (stays numeric!) | `#,##0" units"` | `1,420 units` |
| Phone / 14-digit National ID | **Format as `Text` (`@`) BEFORE typing!** | `29901011234567` (no `E+`!) |
| Safe zero-padded Invoice ID | `"INV-"00000` | `INV-00428` |
| Check mark / Cross threshold | `[>=1][Color10]"✓";[Red]"✗"` | `✓` / `✗` |
| Hindi-Arabic display digits | `[$-2000000]#,##0.00` | `١,٢٤٥.٥٠` *(underlying stays `0-9`!)* |
| Elapsed time `>24` hours | `[h]:mm:ss` | `39:00:00` *(without `[]`, wraps mod 24h!)* |
| Hide zeros (clean heatmaps) | `#,##0;(#,##0);""` | *(blank instead of noisy `0`s)* |

---

## 7. Formula-Driven Conditional Formatting & Advanced Paste Special

*Distilled from Jawish Ep 7–8 (`ZkBsW3ZBrK4`, `8f8TraQeEQQ`) & Fathy Kasim Ep 13 (`rv78Lc5-BTg`).*

### 7.1 High-Value Conditional Formatting Rules (`Home > Conditional Formatting > New Rule > Use a formula`)
- **Highlight entire row when Status = Delayed** (lock column `$K`, leave row `7` relative!): `=$K7="Delayed"`
- **Cross-sheet duplicate SKU alert:** `=COUNTIF(Archive!$A:$A, $A2)>0`
- **Dynamic row striping (survives filtering/sorting better than static fills):** `=MOD(SUBTOTAL(103,$A$2:$A2),2)=0`
- **Variance threshold with absolute margin target (`$M$1`):** `=($E2-$D2)/$D2 >= $M$1`
- **In-cell progress / Gantt bar:** `=AND(F$1>=$C2, F$1<=$D2)` (Date header `F$1` locked to row `1`, Start `$C2` / End `$D2` locked to cols!).

### 7.2 Advanced Paste Special Operations (`Ctrl + Alt + V`)
- **Convert text-numbers instantly (no helper column!):** Copy empty cell or `1` → select text-number range → `Paste Special > Operation: Add` (or `Multiply`) → `OK`.
- **Scale table to `$K` / `$M` in one shot:** Type `1000` in temp cell → Copy → select table → `Paste Special > Divide` → delete `1000`!
- **Update only changed values without wiping blanks:** `Skip blanks` checked.
- **Exact layout clone without overwriting values:** `Paste Special > Formats` + `Column widths` (two fast passes!).
- **Live linked dashboard snapshot (`Camera Tool` / Linked Picture):** Copy range → `Paste > Other Paste Options > Linked Picture` (auto-updates live while letting you place misaligned tables side-by-side cleanly!).
