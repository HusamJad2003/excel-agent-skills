# MegaStat Installation, Bilingual Excel Fixes & Analysis ToolPak

Complete `MegaStat.xlam` setup and troubleshooting runbook combining the verified **KAU STAT 110** video walkthrough (Hamza AL Kassar) with permanent Windows installation, Mark-of-the-Web `Unblock`, and built-in **Analysis ToolPak** enablement.

---

## 1. Source-Grounded Download & KAU `STAT 110` Links

**Verified Video Source:** *"شرح تحميل إضافة الميقاستات على برنامج الإكسل I إحصاء 110 I جامعة الملك عبدالعزيز"* — Hamza AL Kassar (`WqvguzvZ4_c`, `266 s`, ID `90`, transcript `ok`).

1. Browse to King Abdulaziz University (KAU) Department of Statistics faculty portal (search Google: `سعيد الغامدي احصاء`):
   - Home: `https://saalghamdy.kau.edu.sa/Default-0003610-ar`
   - Hover **`الواجبات`** (Assignments) -> **`إحصاء 110`** (STAT 110): `https://saalghamdy.kau.edu.sa/Pages-Stat-110-Homework.aspx`
   - *(Note: Verify external URLs are still live; video timestamp was `10/12/2021`. Blackboard LMS linked at `https://lms.kau.edu.sa`.)*
2. Match the download strictly to your OS & Excel version:
   - **`MegaStat for Windows`**
   - **`MegaStat for Mac 2011`**
   - **`MegaStat for Mac 2016`**

---

## 2. Permanent Folder Installation & Windows `Unblock` (Recommended)

> *Note:* The KAU video launches `MegaStat.xlam` directly from a Bandizip temp folder (which prompts macros on every session). For permanent, hassle-free daily use on Windows, follow these standard Microsoft Office add-in installation steps:

1. **Extract to a Permanent Folder:** Never leave `MegaStat.xlam` inside `Downloads` or a `.zip`/`.rar` archive. Copy `MegaStat.xlam` to:
   - Per-user default add-ins folder: `%APPDATA%\Microsoft\AddIns\MegaStat.xlam`
   - *(Or a dedicated trusted folder such as `C:\ExcelAddIns\MegaStat.xlam`.)*
2. **Windows Mark-of-the-Web `Unblock` (Fixes Blocked Macro Error!):**
   - Right-click **`MegaStat.xlam`** -> **`Properties`** -> bottom of **`General`** tab -> check **`Unblock`** -> **`Apply`** -> **`OK`**.
   - *(PowerShell alternative: `Unblock-File -Path "$env:APPDATA\Microsoft\AddIns\MegaStat.xlam"`)*
3. **Register Permanently in Excel Add-ins:**
   - Open Excel -> **`File > Options > Add-ins`**.
   - Bottom **`Manage:`** dropdown -> **`Excel Add-ins`** -> click **`Go...`**.
   - Click **`Browse...`**, pick `%APPDATA%\Microsoft\AddIns\MegaStat.xlam` -> **`OK`**.
   - Confirm **`MegaStat`** checkbox is checked -> **`OK`**.
4. **Enable Macros (First Launch / Direct Launch):**
   - On **Microsoft Excel Security Notice**, click **`Enable Macros`** (Arabic UI: **`تمكين وحدات الماكرو`**) — **NEVER** `Disable Macros` (`تعطيل وحدات الماكرو`).
   - Open a **Blank workbook** -> **`Data`** (Arabic: **`بيانات`**) -> verify **`MegaStat`** (`Statistics`) appears on the Ribbon!

---

## 3. Verified `MegaStat®` Main Dialog Menu (14 Modules)

Clicking **`Data > MegaStat`** opens the **MegaStat®** window (*buttons: `Clear`, `Cancel`, `Help`*):
1. `Descriptive Statistics`
2. `Frequency Distributions`
3. `Probability`
4. `Confidence Intervals/Sample Size...`
5. `Hypothesis Tests`
6. `Analysis of Variance`
7. `Correlation / Regression`
8. `Time Series / Forecasting`
9. `Chi-Square / Crosstab`
10. `Nonparametric Tests`
11. `Quality Control Process Charts...`
12. *(separator)* `Random Number Generation...`
13. `Output Preferences`
14. `Help / Information`

---

## 4. Bilingual Fix — Arabic Excel to English UI & LTR Direction

Both settings must be changed **separately**, with a **full Excel restart after each**!

| Step | English Excel Path | Arabic Excel Path |
| :--- | :--- | :--- |
| **Fix 1: Display Language** | `File > More... > Options > Language` -> select `English` -> **`Move Up`** -> `OK` -> close ALL Excel windows | `ملف > أكثر... > خيارات > اللغة` -> اختر `الإنجليزية [English]` -> **`تحريك لأعلى`** -> `موافق` -> أغلق إكسل بالكامل |
| **Fix 2: Sheet Direction (LTR)** | `File > More... > Options > Advanced > Display > Default direction` -> **`Left-to-right`** -> `OK` -> close ALL Excel windows | `ملف > أكثر... > خيارات > خيارات متقدمة > عرض > الاتجاه الافتراضي` -> **`من اليسار إلى اليمين`** -> `موافق` -> أغلق إكسل بالكامل |
| **Verify** | Reopen blank workbook -> confirm column **`A`** is on the **far left** and `Data > MegaStat` is visible! | تحقق من أن العمود `A` على **اليسار** |

---

## 5. Troubleshooting Missing `Data > MegaStat` Ribbon Menu

| Symptom | Root Cause | Exact Fix |
| :--- | :--- | :--- |
| **`MegaStat` missing under `Data`** | Clicked `Disable Macros` or `.xlam` not loaded | Close Excel; check `File > Options > Add-ins > Excel Add-ins > Go...` -> tick `MegaStat` (or relaunch `.xlam` and click `Enable Macros`) |
| **Security banner "Microsoft has blocked macros"** | Windows Mark-of-the-Web flag on downloaded `.xlam` | Close Excel -> right-click `MegaStat.xlam` -> `Properties` -> tick **`Unblock`** -> `OK` (or add folder to `Trust Center > Trusted Locations`) |
| **Macro prompt returns every launch** | Running directly inside ZIP/Bandizip `Temp` path | Extract permanently to `%APPDATA%\Microsoft\AddIns\` and load via `Excel Add-ins > Browse` |
| **Crash / Disabled silently on startup** | Excel moved add-in to **Disabled Items** | `File > Options > Add-ins` -> `Manage: Disabled Items` -> `Go...` -> select `MegaStat` -> **`Enable`** -> restart |
| **Menus stay Arabic after `Move Up`** | Excel wasn't completely exited | Open Task Manager (`Ctrl+Shift+Esc`) to close any leftover `EXCEL.EXE`, then reopen |
| **UI is English, column `A` still on right** | `Default direction` still `Right-to-left` | Change `Options > Advanced > Display > Default direction` to **`Left-to-right`** and restart |
| **Mac install failure / version error** | Wrong Mac package or VBA add-in blocked | Match **`Mac 2011`** vs **`Mac 2016`** package; on modern macOS Excel check `Tools > Excel Add-ins` + `Enable Macros` |
| **Need `Correlation` / `ANOVA` / `Regression` without MegaStat** | MegaStat unavailable (e.g., locked corporate PC) | Enable built-in **`Analysis ToolPak`** (`Data > Data Analysis`) — Section 6 below |

---

## 6. Enabling Excel's Built-in `Analysis ToolPak` (`Data > Data Analysis`)

**Preserved NB5 Reference:** *دورة اكسل 2010 درس 41: حزمة ادوات التحليل و معامل الارتباط و المئين و الترتيب* (Mahmoud Mosleh — `[EXCEL] [MEGASTAT]`, NB5 flagged `[NO_TECHNICAL_STEPS]`). Standard Microsoft Office enabling path:
1. **`File > Options > Add-ins`**.
2. **`Manage: Excel Add-ins`** -> **`Go...`**.
3. Check **`Analysis ToolPak`** *(and **`Solver Add-in`** if needed for optimization)* -> **`OK`**.
4. Open **`Data > Analyze > Data Analysis`** (Arabic: **`بيانات > تحليل البيانات`**).
   - Built-in modules include: *Descriptive Statistics, Histogram, Correlation, Covariance, Rank and Percentile, t-Test (Paired / Equal / Unequal Variances), z-Test, F-Test, Anova (Single / Two-Factor), Regression, Exponential Smoothing, Moving Average, Random Number Generation, Sampling*.
- **Output Note:** ToolPak writes **static snapshots** (not live formulas!) — re-run after changing source data, or use dynamic Excel formulas (`statistical-tests-interpretation-and-solver.md`) when live updates are required.

---

## 7. Transparent Source Coverage Notice
- **Verified KAU Video (`WqvguzvZ4_c`):** Download URLs, `Enable Macros`, Arabic-to-English + LTR fix, and 14-item dialog names.
- **NotebookLM NB1–5:** `0` explicit MegaStat entries; `1` Analysis ToolPak summary (`Correlation`, `Rank and Percentile`, `NO_TECHNICAL_STEPS`).
- **Standard Methodology Extensions:** Permanent `%APPDATA%` install, `Unblock-File`, `Disabled Items`, ToolPak dialog enabling, and the statistical test/interpretation/Solver guides in Reference #2 reflect standard Microsoft Excel & introductory applied statistics specifications (not claimed as KAU video quotes).
