# Company Interface App Shell Architecture & No-VBA Sidebars

Exhaustive layout blueprint, design tokens, Corporate Brand Kits, navigation routing, and zero-code sidebar patterns for turning Excel into a cohesive **Company Interface**.

---

## 1. The 5-Zone Desktop App Shell Grid

Every UI worksheet inside a Company Interface workbook shares **identical frozen column/row coordinates** so clicking between modules causes **zero layout jump** — identical to a modern React/Electron app shell!

```text
LTR Coordinates (ws.DisplayRightToLeft = False):
+---------------+---------------------------------------------------------------+
|  Col A:B      |  Row 1: Top Utility Bar (Thin 6px brand accent strip)         |
|  (Width ~24   |  Row 2-3: Module Header (Title · Subtitle · User/Role · Date) |
|   total)      +---------------------------------------------------------------+
|               |  Row 4: 10px breathing spacer                                 |
|  [LOGO]       |  Row 5-8: 4 Live KPI Hero Tiles (or Form Action Toolbar)      |
|  Brand Name   |                                                               |
|  Role Badge   |  Row 9: 10px breathing spacer                                 |
|               |                                                               |
|  [• Home    ] |  Row 10-32: Active Module Content Canvas                      |
|  [  Dashboard]|  (Charts, Data Entry Form, Stock Table, Ledger, Settings)     |
|  [  DataEntry]|                                                               |
|  [  Inventory]|                                                               |
|  [  Account. ]|                                                               |
|  [  ArabicRTL]|                                                               |
|  ------------ |                                                               |
|  [? Help/PDF ]|                                                               |
|  [<- Restore ]|  Row 33-34: Footer Status Bar (Last Refresh · Version · User) |
+---------------+---------------------------------------------------------------+
```

**Exact Dimensions Blueprint (16:9 / 1366×768–1920×1080 laptops):**
- **Sidebar (`Col A` = `3` spacer, `Col B` = `21` labels, or `Col A` = `2.5`, `Col B` = `4` icon, `Col C` = `18` label):** Total width `~24–25` chars (`~185–200 px`).
- **Gutter (`Col D` = `2.5`):** Crisp empty space between dark sidebar and first card — never slam white cards straight against the dark rail unless using a seamless active tab cutout.
- **Content Grid (`Col E` to `Col P`):** `12` equal columns (e.g., width `11` or `12` each = `132–144` chars), making **4 KPI tiles = 3 cols each**, **2 panels = 6 cols each**, or **8+4 split** effortless!
- **Row Heights:**
  - `Row 1`: `6 pt` accent bar (`#185C37` or brand primary)
  - `Row 2`: `30 pt` Module Title (`18–20 pt` bold) + right-aligned date / role badge
  - `Row 3`: `18 pt` Module Subtitle (`9.5–10 pt` muted `#64748B`)
  - `Row 4`: `10 pt` spacer
  - `Rows 5–8`: KPI Hero Tiles (`Row 5` = `6 pt` top color accent strip or label, `Row 6` = `14 pt` label, `Row 7` = `28 pt` big metric, `Row 8` = `16 pt` delta badge `▲ +12.4% vs LM`)
  - Navigation rows: `28–30 pt` height per button (generous touch/click target!)
- **View Defaults on EVERY UI Tab:**
  - `View > Gridlines`: **OFF** (`Alt + W + V + G`)
  - `View > Headings`: **OFF** (optional in Edit mode; OFF in App Shell)
  - `Zoom`: `100%` (or `85%–90%` fitted cleanly for 1366×768 laptops)
  - `Window Freeze Panes`: optional freeze below `Row 3` or keep full shell visible on 1 screen (`Rows 1–34` fits `1080p` cleanly with zero scrollbars!).

---

## 2. Launchpad / Home Splash Page Design

The `Home` sheet acts as the company's **front door**:
1. **Left/Right Dark Sidebar** (consistent with every module).
2. **Hero Welcome Banner:** Company name, greeting (`="Good morning, " & sys_Config!B3` or static `Welcome back`), current date (`=TEXT(TODAY(),"dd mmm yyyy")`), fiscal period, and **Macro / No-Macro status pill** (`"Mode: Hyperlink Web-Safe"` vs `"Mode: Macro Kiosk Active"`).
3. **4 Live Executive KPI Tiles:** Pulled directly via `SUM`/`COUNTIF`/`IF` from `Transactions`, `Inventory`, or `Accounting` (`Revenue MTD`, `Pending Orders`, `Low Stock Alerts`, `Journal Balance`).
4. **Quick Launch Action Cards (2×3 Grid):** Clean white cards (`#FFFFFF`, `1px` `#E2E8F0` border, colored top stripe) giving 1-click access to primary operator workflows (`New Invoice`, `Enter Expense`, `Check Stock`, `Trial Balance`, `Monthly Report PDF`, `Switch Language AR/EN`).
5. **System Integrity Strip (Footer):** Formula health indicator (`=IF(ISERROR(...),"CHECK","OK")`), Workbook Version (`v2.4`), Last Refresh Timestamp, and Support Contact.

---

## 3. Corporate Brand Kits (Dark Sidebar vs Light Sidebar)

| Brand Kit | Sidebar BG | Active Pill | Inactive Text | Canvas BG | Card Surface | Accent | Use Case |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **1. Excel Executive** | `#0F172A` | `#185C37` or `#FFFFFF` | `#CBD5E1` | `#F8FAFC` | `#FFFFFF` | `#185C37` | Default corporate ops, finance, POS, inventory |
| **2. Cobalt Consulting** | `#1E293B` | `#FFFFFF` (navy text) | `#CBD5E1` | `#F1F5F9` | `#FFFFFF` | `#0284C7` | Advisory, executive dashboards, board packs |
| **3. Emerald Clean (Light)** | `#FFFFFF` | `#ECFDF5` (green text) | `#475569` | `#F8FAFC` | `#FFFFFF` | `#059669` | Bright daytime data entry & HR workspaces |
| **4. Warm Architecture** | `#27272A` | `#9A5B32` | `#D4D4D8` | `#FAF9F6` | `#FFFFFF` | `#9A5B32` | Construction, real estate, luxury retail |
| **5. Royal Indigo** | `#1E1B4B` | `#FFFFFF` | `#C7D2FE` | `#F8FAFC` | `#FFFFFF` | `#4F46E5` | SaaS ops, CRM, tech startups |
| **6. Crimson Logistics** | `#18181B` | `#FFFFFF` | `#A1A1AA` | `#F4F4F5` | `#FFFFFF` | `#B91C1C` | Warehousing, fleet, manufacturing |

**Contrast Audit:** On `#0F172A` dark sidebar, inactive text `#CBD5E1` achieves **`11.5:1`** contrast (AAA!). Avoid mid-gray `#475569` text on `#0F172A` (fails WCAG AA!).

---

## 4. Three No-VBA Navigation Methods (Preserved + Upgraded)

**Sources:** *Make Excel Feel Like an App (4 Secret Navigation Tricks)* (Leila Gharani — `557,213` views, https://www.youtube.com/watch?v=pIh0dzyz2bw); *Make a Custom Sidebar in Excel* (Kenji Explains — `698,091` views, https://www.youtube.com/watch?v=fJ7-7irXah8); *The Excel Navigation Bar People Keep Asking Me About* (MyOnlineTrainingHub — `136,677` views, https://www.youtube.com/watch?v=WcYdFXnbzKA); *Design a Professional Excel Dashboard Side Menu (No VBA)* (Other Level's — `IDEA-0216`).

### Method 1 — Built-in Navigation Pane (`View > Navigation`)
- Instant overview of sheets/tables/charts; **Limitation:** Resets on close — good for developers, **not** end-user app shells.

### Method 2 — Persistent Dark App-Style Sidebar (`Ctrl+K` — Recommended No-VBA!)
1. Hide gridlines on `Home` (`Alt + W + V + G`).
2. Fill left sidebar columns (`Col A:C`) with `#0F172A` (dark navy).
3. Style the **active module row** with `#FFFFFF` fill (bold `#0F172A` text) or `#185C37` fill (bold `#FFFFFF` text).
4. Select each sidebar button cell (or transparent rectangle shape overlaying the cell) → press **`Ctrl + K`** → choose **`Place in This Document`** → select target sheet (e.g., `Dashboard!A1`) → **optional ScreenTip** (`"Open Executive KPI Dashboard"`).
5. **Copy-paste** the completed sidebar range/shapes identically to every UI worksheet; change **ONLY which row carries the Active Highlight** on each sheet!
6. **Zero VBA required!** Works in Windows, macOS, Excel for Web, iPad, and Mobile Excel, and shares cleanly as `.xlsx` with zero security warnings!

> **Pro Tip (Leila Gharani):** Use **`=HYPERLINK("#'Dashboard'!A1", "Dashboard")`** formulas when button labels are dynamic or multilingual (`=HYPERLINK("#'" & TargetSheet & "'!A1", LabelCell)`)! Remember `#` for same-workbook references and single quotes `'...'` around sheet names containing spaces!

### Method 3 — Curved Active-Tab Side Menu (Cross-App PowerPoint `Fragment`, No VBA)
*From `IDEA-0216` (Other Level's): solves Excel's lack of native Merge Shapes.*
1. In **Excel**, hide gridlines and headings, insert a colored **Rounded Rectangle** sidebar, and fill background canvas softly.
2. Insert a **Round Same Side Corner Rectangle**, rotate **`270°`**, **`Align Right`**, and drag its yellow handle to create a half-circle active tab pill.
3. Paste the shape into **PowerPoint**, overlay a rectangle, and run **`Shape Format > Merge Shapes > Fragment`** to carve the smooth curved cutout silhouette.
4. Copy the carved cutout back into **Excel**, fill with the canvas color (`#F8FAFC` / `#FFFFFF`), align flush against the active menu slot, overlay transparent icons + `Ctrl+K` text boxes.
5. **Never** write VBA just to switch tabs when `Ctrl+K` hyperlinks or `=HYPERLINK()` achieve the same UX with zero macro warnings.

---

## 5. Exact Arabic / RTL Mirroring of the App Shell

In Excel, enabling **`ws.DisplayRightToLeft = True`** (`Page Layout > Sheet Right-to-Left`) does the mirroring **automatically**:
- **Column `A` moves to the RIGHT edge** of the window — so placing your dark sidebar in **`Col A:C`** puts it on the **RIGHT** in Arabic RTL and on the **LEFT** in English LTR with **one identical cell map**!
- Use a single workbook language/direction toggle in `sys_Config`:
  - `LTR` sheets (`Home`, `Dashboard`, etc.): `rightToLeft = False`, `readingOrder = 1`, left-aligned labels.
  - `RTL` sheets (`ArabicRTL` or bilingual copy): `rightToLeft = True`, `readingOrder = 2`, right-aligned Arabic labels, explicit `readingOrder = 1` ONLY on SKU/code/email/currency number cells.
- **Navigation Icons:** Mirror directional chevrons (`>` becomes `<` for "next/go into"), but **never** mirror clocks, checkmarks, home icons, lock icons, or search magnifiers.
- **Button Placement:** Primary action (`حفظ / Save`) sits on the **left** inside RTL forms; `إلغاء / Reset` sits on the **right**.

---

## 6. Tab Naming & Hidden Layer Contract

| Tab Prefix / Name | Tab Color | Visibility | Purpose |
| :--- | :--- | :--- | :--- |
| `Home`, `Dashboard`, `DataEntry`, `Inventory`, `Accounting` | Dark Navy `#0F172A` or Green `#185C37` | `xlSheetVisible` (gated by Role) | End-user Company UI screens |
| `Reports`, `ArabicRTL` | Teal `#0F766E` | `xlSheetVisible` | Print/PDF views & RTL demo |
| `Transactions`, `Customers`, `Products` | Slate `#64748B` | `Visible` (Admin/Ops) or `Hidden` | `Ctrl+T` official source Tables |
| `Calc_KPIs`, `Calc_Charts` | Amber `#D97706` | `xlSheetHidden` / `VeryHidden` | Staging formulas & chart helper series |
| `sys_Config`, `sys_Users`, `sys_AuditLog` | Red `#991B1B` | **`xlSheetVeryHidden`** | Role table, `tbl_i18n`, app settings, error logs |
| `Archive_2025` | Light Gray `#CBD5E1` | `xlSheetHidden` | Closed fiscal-year snapshots |

**Golden Rule:** Keep **all UI sheet tab names short, space-free, pure ASCII** if referenced by formulas/VBA (or alias friendly Arabic/English labels in the sidebar button text and `Row 2` title!). Space-free ASCII sheet names (`DataEntry`, `TrialBalance`, `ArabicRTL`) eliminate broken quotes in VBA and Power Query.
