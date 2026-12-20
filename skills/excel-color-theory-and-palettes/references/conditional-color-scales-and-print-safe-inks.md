# Conditional Color Scales, Data Bars, Print-Safe Inks & VBA RGB Helpers

Practical rules for making colors work accurately **on screen, in colorblind views, in black-and-white printouts, and inside VBA/COM automation**.

---

## 1. Conditional Formatting Color Rules (Restrained & Legible)

| Visual Type | Safe Hex Stops | Readability Rule |
| :--- | :--- | :--- |
| **Diverging 3-Color Heatmap** (Variance / EBIT) | Min `#FECACA` → Mid `0` `#FFFFFF` → Max `#A7F3D0` | **Light pastel stops only!** Dark text `#0F172A` remains `>10:1` legible in every cell |
| **Sequential 2-Color Scale** (Magnitude) | Min `#F8FAFC` → Max `#BAE6FD` (or `#99F6E4`) | Never use dark saturated navy/red as max fill behind black text |
| **Data Bars (In-Cell)** | Positive `#A7F3D0` or `#BFDBFE` · Negative `#FECACA` | Pastel tint + crisp solid border; **avoid dark `#0F766E` bar fills covering `$` digits!** |
| **Semantic Status Pills** | OK `#ECFDF5`/`#047857` · Warn `#FFFBEB`/`#B45309` · Err `#FEF2F2`/`#B91C1C` | Always pair hue with distinct words (`PAID`/`DUE`/`OVERDUE`) |
| **Icon Sets** | Directional `▲ / — / ▼` | Turn on **Show Icon Only** only beside a dedicated numeric column — never hide audit numbers! |

---

## 2. Print-Safe & Grayscale Ink Rules (`Ctrl + P`)

1. **White Sheet Background First:** Never print solid dark-cockpit backgrounds — swap to Light Print View or enable `Page Layout > Sheet Options > Print > Black and white` sparingly (strips fills!).
2. **Luminance Separation for Grayscale Bars:** Adjacent chart series must differ in **brightness**, not just hue (e.g., Navy `#0F172A` + Emerald `#0F766E` + Sky `#60A5FA` + Amber `#F59E0B` read cleanly even on a B&W laser printer!).
3. **Avoid Thin Yellow Text / Borders on White:** Fails both screen WCAG and laser printouts. Use `#B45309` (dark amber) for readable text.
4. **Borders in Print:** `#CBD5E1` horizontal hairlines + `#0F172A` bottom subtotal + double bottom total survive photocopying without turning into heavy ink grids.

---

## 3. VBA & PowerShell COM Color Helper (Avoid `ColorIndex`!)

Excel COM uses **BGR little-endian Long integers** (`R + G*256 + B*65536`), whereas HTML/CSS/openpyxl use **`RRGGBB`**. Always convert explicitly:

```vba
Public Function HexToRgbLong(ByVal hexCode As String) As Long
    Dim s As String
    s = Replace(Trim$(hexCode), "#", "")
    If Len(s) <> 6 Then HexToRgbLong = RGB(15, 23, 42): Exit Function
    HexToRgbLong = RGB(CLng("&H" & Mid$(s, 1, 2)), _
                       CLng("&H" & Mid$(s, 3, 2)), _
                       CLng("&H" & Mid$(s, 5, 2)))
End Function
```
- **In PowerShell COM:** cast explicitly `[int]($r + $g * 256 + $b * 65536)` to prevent `InvalidCastException` on `Chart.Format.Fill.ForeColor.RGB`.
- **In `openpyxl`:** strip `#` (`"0F766E"`) and prefer explicit `fgColor` on `PatternFill('solid', fgColor='0F766E')`.

---

## 4. Conditional Formatting Formula Grid Trick & `8` Production Rule Patterns

*Distilled from Leila Gharani's [`XHT4paRaY4g`](https://www.youtube.com/watch?v=XHT4paRaY4g) (`1.29M` views, 12 chapters) and TrumpExcel [`fVut66RTIWQ`](https://www.youtube.com/watch?v=fVut66RTIWQ) (`1.56M` views, 6 chapters).*

### The Golden "Test Grid" Rule (Stops 90% of Broken CF Rules!)
1. **Never type a complex CF formula blind** inside `Manage Rules`! First paste it into a blank helper area mirroring your table shape (`row 2` start) and verify **`TRUE`** lights up ONLY on the intended cells.
2. **Relative vs Mixed Locking (`$`):**
   - Whole-row highlight across `A2:H100`: lock the **column only** → `=$F2="OVERDUE"`.
   - Column-only highlight: lock row `=A$2>100`.
   - **Trap:** Writing `=$F$2="OVERDUE"` lights up **either every row or zero rows**!
3. **Rule Order & `Stop If True`:** Put **`EXPIRED` / `CRIT`** rules at the **top** of `Manage Rules`, check **`Stop If True`**, and remember **copy-pasting cells drags duplicate CF rules with them** (use `Paste Values` or `Clear Rules` routinely!).

### `8` Copy-Ready Production CF Formulas (Applies to `A2:H500`)
| # | Use Case | Formula (First Data Row = `2`) | Suggested Fill / Ink |
| :-: | :--- | :--- | :--- |
| 1 | **Clean Zebra Striping** | `=MOD(ROW(),2)=0` | `#F8FAFC` (or Table Style!) |
| 2 | **Active Row Highlight (w/ 1-line VBA)** | `=ROW()=CELL("row")` | `#EFF6FF` (`Calculate` on `SelectionChange`) |
| 3 | **Overdue Aging Ladder (`>90d`)** | `=AND($D2="Open",TODAY()-$E2>90)` | `#FEE2E2` / `#991B1B` bold |
| 4 | **Duplicate Composite Key (ID+Date)** | `=COUNTIFS($A$2:$A$500,$A2,$B$2:$B$500,$B2)>1` | `#FEF3C7` / `#92400E` |
| 5 | **Compare Two Lists (Missing in List B)** | `=COUNTIF($Z$2:$Z$500,$A2)=0` | `#FEE2E2` / `#B91C1C` |
| 6 | **Top 3 Values Highlight** | `=$F2>=LARGE($F$2:$F$500,3)` | `#D1FAE5` / `#047857` |
| 7 | **Milestone / Project Gantt Bar** | `=AND(G$1>=$C2,G$1<=$D2)` *(dates on row `1`)* | `#0F766E` solid bar |
| 8 | **Formula-Error Quarantine Highlight** | `=ISERROR(A2)` | `#FEE2E2` / `#B91C1C` bold |

---

## 5. Why `SumColor` / Counting by Color Is an Anti-Pattern (Video Evidence)

*Distilled from Leila Gharani's [`OrAvtXI8zVw`](https://www.youtube.com/watch?v=OrAvtXI8zVw) (`422K` views, 13 chapters).*
- Changing a cell's fill color **does NOT trigger Excel recalculation** — even with `Application.Volatile` on a custom VBA `SumColor()` UDF, totals go silently stale until someone presses `F9`!
- **Engineering Rule:** **Color is a *result* (output), NEVER a *source of truth* (input)!** Store `"APPROVED"`, `"DISPUTE"`, or `"HOLD"` in a real Status column, drive totals with fast native **`SUMIFS`**, and let Conditional Formatting paint the cell automatically from that Status column!

---

## 6. VBA Corporate Palette Switcher (Rebrand UI Shapes & Headers in 1 Click)

```vba
Option Explicit
Public Sub ApplyCorporateThemeToSheet(ByVal ws As Worksheet, _
                                      ByVal hexPrimary As String, _
                                      ByVal hexAccent As String, _
                                      ByVal hexCanvas As String)
    Dim shp As Shape
    Application.ScreenUpdating = False
    ws.Cells.Interior.Color = HexToRgbLong(hexCanvas)
    ' Recolor tagged navigation / action shapes ("nav_*" active stays accent, others primary)
    For Each shp In ws.Shapes
        If Left$(shp.Name, 4) = "nav_" Then
            If Mid$(shp.Name, 5) = ws.Name Then
                shp.Fill.ForeColor.RGB = HexToRgbLong(hexAccent)
            Else
                shp.Fill.ForeColor.RGB = HexToRgbLong(hexPrimary)
            End If
        End If
    Next shp
    Application.ScreenUpdating = True
End Sub
```

---

## 7. Reference Chapter Benchmarks (from `5,417` Mined Video Chapters)
- **Conditional Formatting Formula Mechanics:** [`XHT4paRaY4g`](https://www.youtube.com/watch?v=XHT4paRaY4g) (*Leila Gharani*, `1.29M` views, 12 chapters)
- **Compare Two Columns for Matches & Diffs:** [`fVut66RTIWQ`](https://www.youtube.com/watch?v=fVut66RTIWQ) (*TrumpExcel*, `1.56M` views, 6 chapters)
- **Sum by Color Pitfalls & Dynamic Update:** [`OrAvtXI8zVw`](https://www.youtube.com/watch?v=OrAvtXI8zVw) (*Leila Gharani*, `422K` views, 13 chapters)
