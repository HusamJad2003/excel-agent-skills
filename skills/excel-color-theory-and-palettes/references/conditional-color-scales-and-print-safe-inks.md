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
