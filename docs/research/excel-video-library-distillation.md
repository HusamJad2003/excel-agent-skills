# Excel, Google Sheets, Accounting & ERP Video Library Distillation

Verified empirical distillation of **`17,160` unique, active YouTube videos** (`4,663.4` hours · `1.31B` views · `17.0M` likes) plus **`120` local `.mp4` training videos** (`2.84 GB`) that ground the **21-skill `excel-agent-skills` library**.

> **Data Integrity Notice:** Every count, view total, duration, channel stat, publication date, URL, and local filename below is extracted programmatically from the three workspace CSV catalogs with **zero overlap** between the Excel/Sheets and ERP/Accounting corpora (`0` duplicate `video_id`s across both CSVs) and **zero fabricated numbers**:
> - `excel_and_gsheets_master_catalog.csv` (`12,426` rows, `2008-07-17` to `2026-12-18`)
> - `erp_odoo_zoho_accounting_dataentry_catalog.csv` (`4,734` rows, `2010-12-21` to `2026-12-19`)
> - `accountant_erp_odoo_zoho_local_mp4_index.csv` (`120` local `.mp4` files, `2,909.72 MB`)
>
> *Scope note:* Video metadata (titles, descriptions, tags, chapters, durations, views, likes, captions) was retrieved via YouTube Data API v3; raw third-party audio transcripts cannot be downloaded via the API (`403`), so all citations rely strictly on verified metadata plus the existing extracted NotebookLM/playbook skills in the workspace. Note also that the earlier standalone Excel-only report (`EXCEL_YOUTUBE_FULL_ANALYSIS.md`) logged `11,048` Excel videos prior to merging the Google Sheets crawl (`12,426` unified rows: `11,068` Excel-only + `1,273` Google Sheets-only + `85` covering both).

---

## 1. Executive Corpus Overview

| Metric | Excel & Google Sheets (`12,426`) | ERP / Odoo / Zoho / Accounting / Data Entry (`4,734`) | Combined Total (`17,160`) |
| :--- | ---: | ---: | ---: |
| **Unique YouTube Videos** | **12,426** | **4,734** | **17,160** |
| **Platform Split (EG)** | `11,068` Excel · `1,273` Sheets · `85` Both | Cross-platform ERP/Accounting/Entry | — |
| **English (`en`)** | 9,330 (75.1%) | 3,081 (65.1%) | **12,411 (72.3%)** |
| **Arabic (`ar`)** | 3,096 (24.9%) | 1,653 (34.9%) | **4,749 (27.7%)** |
| **Total Video Hours** | 3,017.7 h | 1,645.7 h | **4,663.4 h** |
| **Total Views** | 1,039,710,189 | 265,309,912 | **1,305,020,101** |
| **Total Likes** | 15,087,174 | 1,944,376 | **17,031,550** |
| **Has Captions (`True`)** | 2,569 (20.7%) | 115 (2.4%) | **2,684 (15.6%)** |
| **Structured Chapters (`>= 3`)** | 4,025 (32.4%) | 838 (17.7%) | **4,863 (28.3%)** |
| **Publication Span** | `2008-07-17` → `2026-12-18` | `2010-12-21` → `2026-12-19` | `2008-07-17` → `2026-12-19` |
| **Local Offline Archive** | 2 Excel skills `.mp4` in `مهارات/` | 118 ERP/Odoo/Zoho/Accounting `.mp4` | **120 `.mp4` (`2.84 GB`)** |

### Duration Profile (Ideal Learning Sweet Spot)

| Duration Bucket | Excel & Sheets (`12,426`) | Share | ERP / Accounting / Entry (`4,734`) | Share |
| :--- | ---: | ---: | ---: | ---: |
| `< 5 min` (quick tip / overview) | 3,593 | 28.9% | 1,265 | 26.7% |
| `5–15 min` (focused tutorial) | 5,747 | 46.2% | 1,421 | 30.0% |
| `15–30 min` (applied walkthrough) | 1,909 | 15.4% | 1,105 | 23.3% |
| `30–60 min` (deep dive) | 682 | 5.5% | 742 | 15.7% |
| `60+ min` (full system / course) | 495 | 4.0% | 201 | 4.2% |

### Publication Velocity (2018 → 2026)

| Year | Excel & Sheets | ERP / Odoo / Zoho / Accounting / Entry |
| :---: | ---: | ---: |
| 2018 | 537 | 20 |
| 2019 | 786 | 117 |
| 2020 | 1,139 | 256 |
| 2021 | 1,489 | 72 |
| 2022 | 1,043 | 33 |
| 2023 | 975 | 267 |
| 2024 | 1,229 | 564 |
| 2025 | 1,565 | 1,135 |
| 2026 | 1,175 | 2,252 |

> **Key Trend:** Excel & Sheets peaked first in 2021 (`1,489` videos), surged again in **2025 (`1,565`)** driven by Copilot, Python in Excel, `GROUPBY`/`PIVOTBY`, and AI dashboards, while ERP/Odoo/Zoho/Accounting exploded **4x from 2024 (`564`) to 2026 (`2,252`)** — proving why pairing Excel Company UI skills with ERP migration bridges is critical.

---

## 2. Category & Track Breakdown

### 2.1 Excel & Google Sheets (`12,426` Videos · 13 Primary Categories)

| Primary Category | Total | Arabic | English | Hours | Views | Captions % |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| Formulas & Functions | **3,973** | 899 | 3,074 | 715.6 | 309,692,992 | 16.3% |
| Shortcuts, Printing & Tips | **1,987** | 455 | 1,532 | 372.4 | 184,239,262 | 23.3% |
| Apps Script, VBA & Automation | **1,482** | 143 | 1,339 | 558.9 | 85,664,203 | 26.2% |
| Financial, Accounting & Business | **988** | 481 | 507 | 363.0 | 72,773,896 | 21.0% |
| Data Cleaning & Tables | **886** | 327 | 559 | 168.2 | 102,017,854 | 16.0% |
| Charts & Visualization | **601** | 76 | 525 | 118.7 | 55,503,964 | 18.8% |
| Power Query & ETL | **579** | 126 | 453 | 146.1 | 44,220,457 | 23.8% |
| Pivot Tables & Data Model | **440** | 94 | 346 | 138.5 | 40,352,576 | 22.3% |
| Statistics & Analysis | **364** | 75 | 289 | 93.3 | 14,318,608 | 29.4% |
| Full Courses & Projects | **327** | 274 | 53 | 129.4 | 50,162,877 | 14.1% |
| General Spreadsheets & Tips | **299** | 92 | 207 | 51.4 | 17,738,344 | 25.8% |
| AI, Copilot & Gemini/Python | **293** | 40 | 253 | 80.1 | 23,679,433 | 38.6% |
| Dashboards & KPIs | **207** | 14 | 193 | 82.0 | 39,345,723 | 15.5% |

```mermaid
xychart-beta
    title "Excel & Google Sheets Videos by Primary Category (12,426 Total)"
    x-axis ["Formulas", "Shortcuts", "VBA/Script", "Finance", "Cleaning", "Charts", "PQ/ETL", "Pivot/DAX", "Stats", "Courses", "General", "AI/Py", "Dashboards"]
    y-axis "Videos"
    bar [3973, 1987, 1482, 988, 886, 601, 579, 440, 364, 327, 299, 293, 207]
```

### 2.2 ERP, Odoo, Zoho, Accounting & Data Entry (`4,734` Videos · 5 Tracks)

| Track | Total | Arabic | English | Hours | Views | Captions % | Chapters `>=3` |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| **Odoo** | **1,573** | 333 | 1,240 | 505.8 | 7,031,097 | 1.1% | 9.9% |
| **Zoho** | **1,458** | 92 | 1,366 | 606.4 | 173,611,140 | 2.7% | 38.3% |
| **Accounting** | **1,001** | 865 | 136 | 282.1 | 22,072,994 | 2.0% | 7.0% |
| **ERP & SAP / Onyx** | **620** | 353 | 267 | 224.7 | 26,333,693 | 6.0% | 7.9% |
| **Data Entry** | **82** | 10 | 72 | 26.7 | 36,260,988 | 1.2% | 6.1% |

### 2.3 Verified Arabic Supply-Gap Insights

Exact title/topic match counts across `12,426` Excel & Sheets videos show why our bilingual `excel-agent-skills` library fills massive real-world gaps:

| Tool / Keyword | Total Matches (EG) | Arabic Matches | Gap Interpretation |
| :--- | ---: | ---: | :--- |
| `VBA` | 1,798 | 227 | Strong EN supply; ~8:1 EN-to-AR ratio |
| `Power Query` | 1,015 | 152 | Growing AR coverage, ~6.7:1 EN-to-AR |
| `Pivot` | 598 | 127 | Core BI topic (~4.7:1) |
| `VLOOKUP` / `XLOOKUP` | 581 / 253 | 138 / 42 | Legacy lookups still dominate AR tutorials |
| `Apps Script` (GSheets) | 440 | 79 | Major cloud automation opportunity |
| `Conditional Formatting` | 436 | 60 | Essential visual alert skill |
| `FILTER` / `UNIQUE` / `SORT` | 348 / 131 / 153 | 53 / 12 / 21 | Dynamic Arrays remain under-taught in AR |
| `DAX` / `Power Pivot` | 285 / 174 | 37 / 24 | High-value executive gap |
| `Dashboard` | 271 | 19 | ~14:1 EN-to-AR gap — flagship priority |
| `Data Validation` | 266 | 46 | Data-entry accuracy gate |
| `Copilot` / `ChatGPT` / `Gemini` / `Claude` | 116 / 66 / 64 / 51 | 7 / 6 / 7 / 5 | Severe AI-in-Excel gap in Arabic |
| `LAMBDA` / `LET` / `GROUPBY` | 81 / 65 / 63 | 15 / 7 / 14 | Modern Excel 365 frontier |
| `UserForm` / `Macro` | 46 / 116 | 3 / 3 | Desktop app shell & macro gap in Arabic |
| `Python` | 36 | 7 | `=PY()` + `openpyxl` automation gap |
| `Office Script` / `Power Automate` | 5 / 9 | 0 / 0 | **Zero** Arabic titles matched directly |
| `Agent Mode` | 4 | 0 | **Zero** Arabic titles matched directly |
| `MegaStat` | 0 | 0 | Covered exclusively by the user's local `STAT 110` MP4 |
| `QUERY` (GSheets, excl. Power Query) | 10 | — | Distinct from Excel's `Power Query` |

*Note:* Regex word-boundary counts (`title + extracted_topics`) differ slightly from full-description counts in the earlier `EXCEL_YOUTUBE_FULL_ANALYSIS.md` (`QUERY` was separated from `Power Query` here to eliminate false positives).

---

## 3. Top Verified Channels Across the Library

### 3.1 English Excel Channels (by Catalog Volume)

| Channel | Videos | Hours | Total Views | Captions % | Avg Quality Score | Flagship Strength |
| :--- | ---: | ---: | ---: | ---: | ---: | :--- |
| `excelisfun` | 2,335 | 544.3 | 96,470,595 | 22% | 62.6 | Formulas, Power Query, Business Math |
| `TeachExcel` | 701 | 105.9 | 52,890,637 | 3% | 65.9 | Slicer camouflage, VBA, practical tricks |
| `Excel For Freelancers` | 647 | 657.9 | 48,145,070 | **96%** | 78.1 | Full POS, Inventory, Mini-ERP, Login/UI apps |
| `Chester Tugwell` | 607 | 59.0 | 36,168,894 | 0% | 71.6 | Invoices, Power Automate, concise recipes |
| `Tiger Spreadsheet Solutions` | 525 | 213.7 | 9,446,816 | 0% | 60.3 | Trackers, templates, formulas |
| `TrumpExcel` | 498 | 90.7 | 55,259,728 | 41% | 72.8 | Dashboards, cleaning, shortcuts |
| `Chandoo` | 442 | 135.3 | 51,556,740 | 0% | 73.2 | Dashboards, Power Query, DAX, VBA |
| `Excel Campus - Jon` | 413 | 56.7 | 68,260,515 | 3% | 73.4 | PivotTables, VBA basics, productivity |
| `MyOnlineTrainingHub` | 402 | 75.3 | 66,917,425 | 40% | 83.6 | 1-click dashboards, Power Query, Copilot |
| `Leila Gharani` | 401 | 70.0 | **204,112,881** | 60% | **88.2** | Dynamic Arrays, App UI, Python, Office Scripts |
| `MyExcelOnline.com` | 269 | 31.1 | 3,071,986 | **94%** | 66.8 | PivotTable & Slicer masterclasses |
| `Kenji Explains` | 229 | 50.8 | 66,374,849 | 26% | 86.2 | McKinsey charts, VBA, Gantt, cleaning |
| `Excel Tutorials by EasyClick Academy` | 213 | 12.3 | 57,775,735 | **99%** | 79.9 | Crisp micro-tutorials (Print Area, Histograms) |
| `Goodly` | 184 | 40.9 | 4,758,356 | 0% | 76.7 | Advanced Power Query & M patterns |
| `Simple Sheets` | 148 | 15.3 | 2,171,112 | 20% | 60.8 | Financial & operational templates |

### 3.2 Arabic Excel Channels (by Catalog Volume)

| Channel | Videos | Hours | Total Views | Captions % | Avg Quality Score | Flagship Strength |
| :--- | ---: | ---: | ---: | ---: | ---: | :--- |
| المجلة الثقافية (`Cultural Magazine`) | 524 | 51.4 | 32,566,072 | 0% | 71.9 | No-VBA data entry forms, print-to-1-page, tips |
| عصام الصياد (`Essam El-Sayad`) | 455 | 88.8 | 8,685,816 | 0% | 69.3 | Practical accounting & Excel tricks |
| `Excel With Me` — ممدوح صلاح الدين | 328 | 65.7 | 4,356,033 | 12% | 69.0 | Full HR, purchasing/sales & inventory apps |
| `Excel Online` - اكسل أونلاين | 210 | 43.1 | 6,498,414 | 0% | 71.5 | Interactive dashboards & checklists |
| `AAA Excel's Power` | 206 | 70.9 | 1,190,956 | 0% | 66.5 | Full Power Query course |
| `KAFS TOP` | 175 | 11.5 | 3,441,813 | 0% | 64.3 | Tables, formatting & quick guides |
| `Mohamed Al Assaal` - اتعلم مع العسال | 165 | 35.0 | **33,974,370** | 0% | **79.9** | Zero-to-hero series, PivotTables, Dashboards |
| `ALMUNTHIR SAFFAN` (المنذر سفان) | 132 | 26.7 | 15,895,880 | 0% | 77.1 | VBA course, Login Form, Power Pivot, AI |
| مدرسة تحليل البيانات | 131 | 30.7 | 327,988 | 0% | 61.9 | Full data-analysis projects |
| `Mahmoud Osman` — `MR Excel` | 93 | 27.5 | 547,907 | 0% | 66.8 | Interactive dashboards & trackers (2026) |

### 3.3 Google Sheets Channels

| Channel | Videos | Lang | Hours | Total Views | Avg QS |
| :--- | ---: | :---: | ---: | ---: | ---: |
| `Mohammad Rameez Imdad` | 307 | EN | 49.2 | 1,875,355 | 65.7 |
| `Modern School Bus` | 225 | EN | 19.2 | 2,623,994 | 61.0 |
| `eLearn School` | 187 | AR | 47.9 | 190,092 | 58.5 |
| `Ecommerce Formulas` | 102 | 101 AR / 1 EN | 31.1 | 500,206 | 60.5 |
| `Spreadsheet Life` | 70 | EN | 15.0 | 1,206,260 | 69.4 |
| `Analytics with Adam` | 39 | EN | 3.7 | 785,428 | 68.7 |
| `bpwebs` | 32 | EN | 3.5 | 666,342 | 68.7 |
| `Champion \| Google Sheets Dashboard & AI` | 21 | EN | 4.3 | 424,869 | 68.9 |
| `ElSearshgy` - السيرشجى | 29 | AR | 5.5 | 124,223 | 68.1 |

### 3.4 ERP, Odoo, Zoho, Accounting & Data Entry Channels

| Channel | Videos | Dominant Track | Lang Split | Hours | Total Views |
| :--- | ---: | :--- | :---: | ---: | ---: |
| `Zenatta Consulting` | 451 | Zoho | 451 EN | 202.1 | 1,569,474 |
| `Cybrosys Technologies` | 446 | Odoo | 446 EN | 95.4 | 421,305 |
| `Zoho Books` | 422 | Zoho | 422 EN | 144.0 | 1,261,169 |
| `Zoho` | 421 | Zoho | 421 EN | 175.9 | 168,059,733 |
| `Odoo` | 415 | Odoo | 415 EN | 227.3 | 677,142 |
| `E-Accounting & ERP` | 294 | Odoo | 294 AR | 54.3 | 4,250,306 |
| `AMS` للمحاسبة و الضرائب | 261 | Accounting | 261 AR | 20.6 | 1,948,778 |
| `Ultimate Solutions Egy` | 250 | ERP & SAP / Onyx | 249 AR / 1 EN | 46.0 | 726,516 |
| `ODOO IT YOURSELF` | 213 | Odoo | 213 EN | 36.7 | 1,447,935 |
| `Accounts Expert` | 191 | ERP & SAP / Onyx | 191 EN | 140.9 | 8,000,498 |
| `Ibrahim Ramadan` - إبراهيم رمضان | 181 | Odoo | 172 AR / 9 EN | 84.3 | 727,721 |
| `Mahmoud Kamal Eid` | 135 | Accounting | 135 AR | 68.5 | 3,293,869 |
| `Drew Brockbank` — Brockbank Consulting | 100 | Zoho | 100 EN | 79.6 | 1,195,294 |
| محاسبة تيوب | 98 | Accounting | 98 AR | 33.2 | 3,178,419 |
| `Computer Gyan` | 58 | Data Entry | 58 EN | 19.6 | 7,186,535 |
| عبودي افندي - `Abody Afandi` | 57 | Zoho | 57 AR | 11.9 | 169,212 |

---

## 4. Curated Top Real Videos by Domain (All URLs & Stats Verified)

### 4.1 Company UI, App Shells, Login Screens & Dashboards

| Title (Verbatim) | Channel | Lang | Min | Views | Date |
| :--- | :--- | :---: | ---: | ---: | :--- |
| [Make Excel Feel Like an App (4 Secret Navigation Tricks)](https://www.youtube.com/watch?v=pIh0dzyz2bw) | `Leila Gharani` | EN | 9.9 | 557,213 | 2026-01-29 |
| [Excel VBA Navigation Menu: Horizontal Tabs That Save Screen Space](https://www.youtube.com/watch?v=qxVl2vjWRUw) | `Excel For Freelancers` | EN | 24.2 | 677,109 | 2017-08-03 |
| [Excel User Login & Security Rights: Each User Sees Only Their Sheets](https://www.youtube.com/watch?v=0ahYoy5L3ec) | `Excel For Freelancers` | EN | 52.5 | 368,195 | 2017-09-05 |
| [صنع واجهة دخول اسم مستخدم وكلمة مرور على الإكسل Excel Username and Password Form](https://www.youtube.com/watch?v=GoEFqD3NLfc) | `ALMUNTHIR SAFFAN` | AR | 19.9 | 134,547 | 2021-05-06 |
| [Interactive Excel Dashboards & ONE CLICK Update!](https://www.youtube.com/watch?v=K74_FNnlIF8) | `MyOnlineTrainingHub` | EN | 52.4 | 10,499,520 | 2017-12-19 |
| [Full Project in Excel with Interactive Dashboard](https://www.youtube.com/watch?v=XeWfLNe3moM) | `Data Tutorials` | EN | 103.3 | 1,048,327 | 2023-03-17 |
| [اعمل لوحة تحكم احترافيه في الاكسل في نص ساعه - حلقه 14](https://www.youtube.com/watch?v=PsGdCePVsPw) | `Mohamed Al Assaal` | AR | 32.4 | 675,929 | 2021-03-30 |
| [كيفية عمل Dashboard تفاعليه فى الاكسل](https://www.youtube.com/watch?v=bC0CpqsniOQ) | `Excel Online` | AR | 49.2 | 319,456 | 2021-01-03 |

*All exact integer view counts and publication dates above are read directly from the workspace CSV catalogs.*

### 4.2 Macros, VBA, UserForms & No-Code Data Entry Forms

| Title (Verbatim) | Channel | Lang | Min | Views | Date |
| :--- | :--- | :---: | ---: | ---: | :--- |
| [SUPER EASY Excel Data Entry Form (NO VBA)](https://www.youtube.com/watch?v=cNpFB8M1-dI) | `Leila Gharani` | EN | 6.4 | 2,213,070 | 2019-06-06 |
| [How to Create & Use Excel Macros (Real world example)](https://www.youtube.com/watch?v=An-2Nxf_Dms) | `Leila Gharani` | EN | 10.2 | 2,034,469 | 2021-04-01 |
| [How To Create An Excel Data Entry Form WITHOUT A UserForm](https://www.youtube.com/watch?v=SnA3cct-2IM) | `Excel For Freelancers` | EN | 70.8 | 1,537,305 | 2018-08-21 |
| [Learn Excel MACROS in 10 Minutes Using Real World Examples](https://www.youtube.com/watch?v=IZY0SpSpYTM) | `Kenji Explains` | EN | 9.2 | 1,403,831 | 2022-10-09 |
| [Learn Excel VBA to Automate Anything](https://www.youtube.com/watch?v=YWJ1OIfQakQ) | `Kenji Explains` | EN | 14.0 | 978,988 | 2023-05-21 |
| [Excel VBA tutorial for beginners: The Visual Basic Editor (VBE)](https://www.youtube.com/watch?v=NpvvwrdDcQk) | `Leila Gharani` | EN | 21.9 | 628,742 | 2018-03-29 |
| [Learn VBA & Excel Macros in 20 minutes - with code samples](https://www.youtube.com/watch?v=5k-KpSkrROw) | `Chandoo` | EN | 24.8 | 346,072 | 2021-07-01 |
| [ChatGPT Excel VBA: GPT-5 Builds A Full Contact Manager App](https://www.youtube.com/watch?v=poOKzdyEnxI) | `Excel For Freelancers` | EN | 35.0 | 148,020 | 2025-08-19 |
| [كيفية عمل نموذج احترافي لإدخال وترحيل البيانات في الإكسيل بدون كتابة أكواد](https://www.youtube.com/watch?v=1U5NdPD9Kac) | المجلة الثقافية | AR | 16.5 | 255,363 | 2025-09-02 |
| [برمجة الإكسل — عمل نموذج إدخال بيانات داخل شيت الإكسيل excel vba](https://www.youtube.com/watch?v=HdIxUIk-aSc) | الحسن أبوالخير | AR | 42.6 | 1,385,917 | 2020-11-15 |
| [برمجة الإكسل - الدرس 01 - التعرف على الواجهة الرئيسية لمحرر الفيجوال بيسك](https://www.youtube.com/watch?v=I8YD4qJ_4Po) | `ALMUNTHIR SAFFAN` | AR | 10.1 | 337,756 | 2019-04-20 |
| [صناعة واجهة إدخال بيانات على الإكسل - بناء برنامج إدخال بيانات - الدرس 14](https://www.youtube.com/watch?v=xcgF6zysIyg) | `ALMUNTHIR SAFFAN` | AR | 24.3 | 324,055 | 2020-06-18 |

### 4.3 Office Scripts & Power Automate

| Title (Verbatim) | Channel | Min | Views | Date |
| :--- | :--- | ---: | ---: | :--- |
| [Power Automate Desktop Tutorial: Web Scraping Made Easy (Free, No Code)](https://www.youtube.com/watch?v=DgBZiBIgh3w) | `Leila Gharani` | 13.2 | 1,524,675 | 2022-02-10 |
| [Power Automate Tutorial for Beginners (2 Real Examples)](https://www.youtube.com/watch?v=SUsik0FGzI0) | `Leila Gharani` | 15.0 | 1,067,288 | 2021-02-16 |
| [How to Use Power Automate to Send Emails from Excel with PERSONAL Attachments](https://www.youtube.com/watch?v=ku0NM9jhp-A) | `Leila Gharani` | 11.2 | 534,679 | 2021-04-29 |
| [Power Automate + Office Scripts: Format Every Excel File](https://www.youtube.com/watch?v=v-_joMcPpLI) | `Leila Gharani` | 12.1 | 469,101 | 2021-08-12 |
| [Do You Need to SWITCH from Excel VBA Macros to Office Scripts?](https://www.youtube.com/watch?v=DOvHqukAGTY) | `Leila Gharani` | 13.0 | 425,725 | 2021-05-20 |
| [Automatically Move Completed Tasks to an Archive (Office Scripts & Power Automate)](https://www.youtube.com/watch?v=Y7PoYlZUMgo) | `Leila Gharani` | 20.1 | 275,712 | 2023-04-06 |
| [Automate Reports in Excel using Office Scripts - Auto Format Reports](https://www.youtube.com/watch?v=z-62JPTqgiw) | `Sharon Smith` | 4.7 | 253,943 | 2023-09-11 |
| [No More VBA. ChatGPT automates boring work with Office Scripts](https://www.youtube.com/watch?v=70AyXUoBRqw) | `MyOnlineTrainingHub` | 6.7 | 161,024 | 2023-07-25 |
| [Office Scripts vs VBA In Excel: Which Should You Use?](https://www.youtube.com/watch?v=d4Dx1N4p_OE) | `Excel For Freelancers` | 21.0 | 15,385 | 2025-06-14 |

### 4.4 Full Business Applications: Accounting, POS, Inventory, HR & CMMS

| Title (Verbatim) | Channel | Lang | Min | Views | Date |
| :--- | :--- | :---: | ---: | ---: | :--- |
| [How To Create A Powerful Point Of Sale (POS) Application In Excel](https://www.youtube.com/watch?v=C-jw10s8esw) | `Excel For Freelancers` | EN | 100.0 | 9,349,578 | 2020-02-25 |
| [Excel Inventory Management System: Purchases & Sales Part 1](https://www.youtube.com/watch?v=-1N0L-FDWCs) | `Excel For Freelancers` | EN | 63.2 | 2,179,073 | 2018-08-28 |
| [How To Create A Complete Inventory Management System In Excel](https://www.youtube.com/watch?v=Mh9cHoXaBug) | `Excel For Freelancers` | EN | 153.5 | 1,884,201 | 2023-05-30 |
| [Restaurant Touchscreen Point Of Sale POS Application In Excel](https://www.youtube.com/watch?v=1xyvioUP8Ls) | `Excel For Freelancers` | EN | 190.2 | 1,485,818 | 2020-05-26 |
| [Mini ERP Application With Invoicing, Purchasing & Dashboard In Excel](https://www.youtube.com/watch?v=4_mbTZgfoz0) | `Excel For Freelancers` | EN | 119.3 | 1,193,507 | 2020-10-27 |
| [Excel Maintenance Tracker: Work Orders, Scheduler & Dashboard](https://www.youtube.com/watch?v=5hNvxqVNJOY) | `Excel For Freelancers` | EN | 139.2 | 541,173 | 2022-02-22 |
| [Mini CRM Application In Excel](https://www.youtube.com/watch?v=KMN0nELzcas) | `Excel For Freelancers` | EN | 91.7 | 535,364 | 2020-09-08 |
| [Mini Accounting Software In Excel: Invoices, Inventory & More](https://www.youtube.com/watch?v=itHilzsUHck) | `Excel For Freelancers` | EN | 213.7 | 303,683 | 2022-06-14 |
| [Create an Automated Inventory Management System in Excel](https://www.youtube.com/watch?v=9ylk6G-Qux0) | `MyOnlineTrainingHub` | EN | 15.8 | 301,193 | 2025-10-14 |
| [ACCOUNTING BASICS: Debits and Credits Explained](https://www.youtube.com/watch?v=VhwZ9t2b3Zk) | `Accounting Stuff` | EN | 5.7 | 3,079,629 | 2018-08-29 |
| [Xero Tutorial 2026 / Learn Bookkeeping with Xero in 15 Minutes](https://www.youtube.com/watch?v=55sNWGhQq4E) | `Stewart Gauld` | EN | 16.1 | 377,618 | 2024-07-03 |
| [Top 5 Reconciliation Hacks in Excel / AI + Manual](https://www.youtube.com/watch?v=au4WqShy2to) | `Accounts Expert` | EN | 31.9 | 61,097 | 2026-09-19 |
| [كورس مبادئ المحاسبة المالية كامل في ساعتين فقط](https://www.youtube.com/watch?v=IQyRSzI0Bvs) | `The Accounting Planet` | AR | 131.6 | 1,588,660 | 2020-08-25 |
| [المحاسبه الماليه / تمرين شامل (1) علي دفتر اليوميه والأستاذ وميزان المراجعه](https://www.youtube.com/watch?v=nfc5lN1jpi4) | `Mahmoud Kamal Eid` | AR | 27.8 | 787,388 | 2022-11-06 |
| [طريقة عمل كشف حضور و غياب للموظفين](https://www.youtube.com/watch?v=Lh129jBy85k) | المجلة الثقافية | AR | 11.9 | 334,919 | 2020-06-06 |

### 4.5 ERP, SAP, Onyx Pro, Odoo & Zoho

| Track | Title (Verbatim) | Channel | Lang | Min | Views | Date |
| :--- | :--- | :--- | :---: | ---: | ---: | :--- |
| **ERP/SAP** | [What is SAP? SAP tutorial for beginners](https://www.youtube.com/watch?v=JjrcxsniXvc) | `BuddyFromIT` | EN | 10.2 | 1,345,709 | 2021-08-17 |
| **ERP/SAP** | [SAP MM Full Course — Zero to Hero (2025 Edition)](https://www.youtube.com/watch?v=iaD-pyE03lc) | `Accounts Expert` | EN | 375.0 | 1,015,577 | 2025-05-26 |
| **ERP/SAP** | [Onyx Pro ERP المحاضرة الأولى تهيئة نظام اونكس برو](https://www.youtube.com/watch?v=YsliTMPRcBg) | `Ultimate Solutions Egy` | AR | 12.9 | 81,536 | 2020-08-16 |
| **ERP/SAP** | [الورشة الأولى / المحاسبة المالية باستخدام ERP & AI](https://www.youtube.com/watch?v=WzZDnDfpbvg) | `E-Accounting & ERP` | AR | 156.9 | 22,443 | 2026-11-29 |
| **Odoo** | [كل اللى محتاج تعرفه عن نظام Odoo — الحلقة الأولى](https://www.youtube.com/watch?v=qzdnIG4VBRc) | `E-Accounting & ERP` | AR | 10.8 | 813,131 | 2023-01-03 |
| **Odoo** | [اعداد شجرة الحسابات في odoo — الحلقة الثانية](https://www.youtube.com/watch?v=aJR8WNzTt80) | `E-Accounting & ERP` | AR | 8.5 | 316,867 | 2023-01-12 |
| **Odoo** | [Odoo Beginner's Guide](https://www.youtube.com/watch?v=QuC6rc2q2mg) | `ODOO IT YOURSELF` | EN | 12.1 | 237,528 | 2025-07-03 |
| **Odoo** | [Inventory Basics: Receive and Store Stock / Odoo Inventory](https://www.youtube.com/watch?v=0r575dWbkMk) | `Odoo` | EN | 9.6 | 201,311 | 2024-12-27 |
| **Zoho** | [Learn Zoho Books in One Video — Complete Course 2026](https://www.youtube.com/watch?v=NTcqGy3o8p8) | `Accounts Expert` | EN | 306.1 | 98,036 | 2026-06-17 |
| **Zoho** | [Zoho Inventory Tutorial](https://www.youtube.com/watch?v=Fp7j3j0z1gk) | `Stewart Gauld` | EN | 15.2 | 94,839 | 2025-04-23 |
| **Zoho** | [شرح Zoho Books — الدرس 1: مقدمة وإدارة المخزون](https://www.youtube.com/watch?v=3SXani485O4) | عبودي افندي | AR | 8.2 | 49,640 | 2024-03-21 |
| **Zoho** | [شرح زوهو بوكس في 60 دقيقة — السعودية](https://www.youtube.com/watch?v=kVNpjHmxFec) | مدرار المتكاملة | AR | 60.0 | 16,215 | 2026-04-27 |

### 4.6 Data Entry, Cleaning, Tables, Printing & Shortcuts

| Title (Verbatim) | Channel | Lang | Min | Views | Date |
| :--- | :--- | :---: | ---: | ---: | :--- |
| [Data Entry using Form in Microsoft Excel](https://www.youtube.com/watch?v=7gikY2_xgJU) | `StudySpan` | EN | 8.4 | 11,703,597 | 2021-05-28 |
| [Office Work in Excel — Data Entry, Excel Operator, Accountant](https://www.youtube.com/watch?v=I96TY8xjiSY) | `Computer Gyan` | EN | 19.1 | 1,834,055 | 2023-06-10 |
| [Data Entry Work Complete Tutorial in Excel (2023)](https://www.youtube.com/watch?v=ZpL4G_F5G7M) | `Computer Gyan` | EN | 25.2 | 1,754,390 | 2023-01-21 |
| [Excel Shortcuts You SHOULD Know!](https://www.youtube.com/watch?v=Xe4U_-o_EWw) | `Leila Gharani` | EN | 8.8 | 2,234,455 | 2019-04-11 |
| [Master Data Cleaning Essentials on Excel in Just 10 Minutes](https://www.youtube.com/watch?v=jxq4-KSB_OA) | `Kenji Explains` | EN | 10.3 | 1,610,653 | 2023-06-11 |
| [Three EASY Ways to Find and Remove Duplicates in Excel](https://www.youtube.com/watch?v=ADArCWLz55Y) | `Leila Gharani` | EN | 8.9 | 1,467,889 | 2021-07-22 |
| [How to Set the Print Area in Excel (Step by Step)](https://www.youtube.com/watch?v=Mrt4v0ysA8w) | `EasyClick Academy` | EN | 4.6 | 921,110 | 2021-10-18 |
| [أسهل طريقة لطباعة كامل ورقة العمل في صفحة واحدة في برنامج الإكسيل](https://www.youtube.com/watch?v=ffwSNRrjT_0) | المجلة الثقافية | AR | 1.4 | 1,142,341 | 2021-07-12 |

### 4.7 Power Query, ETL, PivotTables, DAX & Dynamic Arrays

| Title (Verbatim) | Channel | Min | Views | Date |
| :--- | :--- | ---: | ---: | :--- |
| [How to use Microsoft Power Query](https://www.youtube.com/watch?v=0aeZX1l4JT4) | `Kevin Stratvert` | 16.6 | 3,458,099 | 2020-11-24 |
| [Power Query for Beginners: Automate Your Excel Work in 25 Mins](https://www.youtube.com/watch?v=x7mzOYEn0XA) | `Leila Gharani` | 27.0 | 977,251 | 2025-07-24 |
| [How To Import & Clean Messy Accounting Data / SAP Data](https://www.youtube.com/watch?v=TjGbOoKvZ7M) | `Leila Gharani` | 20.6 | 641,232 | 2021-03-04 |
| [Combine Multiple Excel Files into One with Power Query](https://www.youtube.com/watch?v=fHFUh6EhBcw) | `Leila Gharani` | 10.5 | 1,649,333 | 2020-05-21 |
| [Convert PDF to Excel with Power Query (Free, Refreshable)](https://www.youtube.com/watch?v=p2304BjvrB8) | `Leila Gharani` | 11.5 | 1,127,958 | 2020-10-15 |
| [Use Power Query Better Than 99% Of People](https://www.youtube.com/watch?v=v3ZPfEkbNJQ) | `Goodly` | 47.7 | 263,196 | 2026-08-26 |
| [Introduction to Pivot Tables, Charts, and Dashboards (Part 1)](https://www.youtube.com/watch?v=9NUjHBNWe9M) | `Excel Campus - Jon` | 14.8 | 15,559,561 | 2015-02-04 |
| [Excel Pivot Table EXPLAINED in 10 Minutes](https://www.youtube.com/watch?v=UsdedFoTA68) | `Leila Gharani` | 13.4 | 4,490,369 | 2020-06-18 |
| [I Replaced My Pivot Tables with 2 New Functions / GROUPBY & PIVOTBY](https://www.youtube.com/watch?v=mCJzhCxEQlM) | `Leila Gharani` | 16.6 | 598,871 | 2024-01-12 |
| [How to Use XLOOKUP in Excel (5 Practical Examples)](https://www.youtube.com/watch?v=4c0CLUER6nw) | `Leila Gharani` | 13.6 | 3,989,799 | 2019-11-28 |
| [14 New Excel Functions: TEXTSPLIT, VSTACK, TAKE and More](https://www.youtube.com/watch?v=VWcLM6_Q_00) | `Leila Gharani` | 10.8 | 861,973 | 2022-03-17 |
| [Searchable Drop Down List in Excel (FILTER Function)](https://www.youtube.com/watch?v=Z-h2UER3b_0) | `Leila Gharani` | 11.0 | 2,078,585 | 2019-01-24 |

### 4.8 Charts, Consulting Visuals & Statistics

| Title (Verbatim) | Channel | Min | Views | Date |
| :--- | :--- | ---: | ---: | :--- |
| [The Excel Timeline chart you'll actually keep using](https://www.youtube.com/watch?v=GP1W4fKWUrA) | `Leila Gharani` | 10.9 | 846,079 | 2025-11-25 |
| [Make Beautiful Excel Charts Like The Economist](https://www.youtube.com/watch?v=wP8NWRR0Fdg) | `Leila Gharani` | 19.1 | 662,673 | 2024-03-14 |
| [Stop Making Default Charts! Create McKinsey Visuals in 90s](https://www.youtube.com/watch?v=-Pi68IkutaQ) | `Leila Gharani` | 10.6 | 297,104 | 2024-04-16 |
| [Make Impressive McKinsey Visuals in Excel!](https://www.youtube.com/watch?v=FvjuF9swbdw) | `Kenji Explains` | 16.8 | 482,452 | 2023-10-29 |
| [Make This Awesome Gantt Chart in Excel](https://www.youtube.com/watch?v=1y40xTIEKbs) | `Kenji Explains` | 17.2 | 1,506,430 | 2024-03-03 |
| [Excel Solver: Solve What Goal Seek Can't](https://www.youtube.com/watch?v=dRm5MEoA3OI) | `Leila Gharani` | 9.9 | 1,222,862 | 2017-09-28 |
| [How to Make a Histogram in Excel](https://www.youtube.com/watch?v=yh5ihdHwmTk) | `EasyClick Academy` | 4.6 | 1,084,226 | 2022-06-15 |
| [Forecasting in Excel with Seasonality (Forecast Sheet)](https://www.youtube.com/watch?v=j22tLUQQDh4) | `Leila Gharani` | 5.7 | 996,742 | 2021-11-11 |
| [Learn Regression Analysis in Excel in Just 12 Minutes](https://www.youtube.com/watch?v=HyYvH3jSrVQ) | `Kenji Explains` | 12.6 | 291,291 | 2024-11-03 |

### 4.9 Google Sheets, Apps Script, AI, Copilot & Python in Excel

| Title (Verbatim) | Channel | Lang | Min | Views | Date |
| :--- | :--- | :---: | ---: | ---: | :--- |
| [Google Sheets Tutorial for Beginners](https://www.youtube.com/watch?v=TENAbUa-R-w) | `Kevin Stratvert` | EN | 49.2 | 1,757,323 | 2022-11-14 |
| [How To Use Google Gemini To Create a Google Sheets Dashboard](https://www.youtube.com/watch?v=zkGoagGpeuY) | `AIC Certified Accountants` | EN | 14.4 | 436,115 | 2025-04-15 |
| [Google Apps Script for Beginners: Start Automating Google Sheets](https://www.youtube.com/watch?v=8UmdqwY9AdA) | `Analytics with Adam` | EN | 8.1 | 414,623 | 2024-05-14 |
| [Create HTML Data Entry Form for Google Sheets (D30)](https://www.youtube.com/watch?v=wMBeXU3Kmeg) | `Mohammad Rameez Imdad` | EN | 6.6 | 261,947 | 2025-07-19 |
| [Build a POS System — Claude Code + VS Code + Google Sheets](https://www.youtube.com/watch?v=i9kOEIDyvPw) | `Mohammad Rameez Imdad` | EN | 11.6 | 220,747 | 2026-04-30 |
| [Turn Google Sheets Data into a Dynamic HTML Dashboard Web App](https://www.youtube.com/watch?v=VjIYVhU-QlA) | `Sheets Ninja` | EN | 23.6 | 179,591 | 2025-08-28 |
| [002 / n8n with Karim / How to connect Google Sheets to Gmail](https://www.youtube.com/watch?v=HdU_jOthCDc) | `Kariim Nabiil` | AR | 21.1 | 139,046 | 2025-05-24 |
| [مش Dashboard بس! سيستم كامل للبزنس بـ Google app script و الـ Ai](https://www.youtube.com/watch?v=8YYYzgKEQgU) | `Mazen Analytics` | AR | 29.1 | 53,402 | 2026-05-30 |
| [Bring ChatGPT INSIDE Excel to Solve ANY Problem Lightning FAST](https://www.youtube.com/watch?v=kQPUWryXwag) | `Leila Gharani` | EN | 11.8 | 3,038,570 | 2023-02-06 |
| [Microsoft Copilot Tutorial](https://www.youtube.com/watch?v=d-CuF6dlqLg) | `Kevin Stratvert` | EN | 14.2 | 1,997,560 | 2024-07-29 |
| [Python in Excel Tutorial for Beginners (=PY, pandas, Charts)](https://www.youtube.com/watch?v=FbBXtqtRnWU) | `Leila Gharani` | EN | 19.0 | 1,983,649 | 2023-08-22 |
| [How to Use Copilot in Excel (Real Examples)](https://www.youtube.com/watch?v=YOeW8UIWJRQ) | `Leila Gharani` | EN | 10.6 | 989,781 | 2024-11-07 |
| [NEW Excel COPILOT Function Will Replace Half of What You Do](https://www.youtube.com/watch?v=ITjl7J7zJro) | `MyOnlineTrainingHub` | EN | 6.3 | 412,301 | 2025-08-19 |
| [How to Use Claude for Excel (Step-by-Step Tutorial)](https://www.youtube.com/watch?v=9OsKjq_rVXc) | `Kevin Stratvert` | EN | 9.4 | 327,156 | 2026-05-04 |

---

## 5. Local Offline MP4 Archive Audit (`120` Files · `2,909.72 MB`)

| Folder | Files | Size (MB) | Dup Flags | Primary Coverage | Documented Gaps |
| :--- | ---: | ---: | :---: | :--- | :--- |
| `erp/` | 40 | 829.6 | 0 | General ERP, SAP, Onyx Pro, ERPNext, Target, Sajaya, iMAX, E-Invoicing, HR | Add modern `ERPNext`, `Dynamics 365`, `SAP FICO` paths |
| `odoo/` | 32 | 706.3 | **2** | Sequential AR Odoo course (Install → COA → Journal → Stock → PO/SO → Financial Statements → CRM/Studio) | Missing `HR/Payroll`, `POS`, `MRP` (covered in YouTube CSV) |
| `zoho/` | 32 | 631.4 | 0 | Nearly complete AR Zoho Books + Inventory series (`01` → `30-01`, UoM, Composite Items, Branches, VAT, Opening Balances) | Only Lesson `24` missing |
| `محاسبة/` | 14 | 710.5 | 0 | Double Click ERP (`205.4 MB`), Peachtree, Xtra, COA setup, 1 Python accounting project | Missing QuickBooks Online, Xero, advanced VAT reconciliation |
| `مهارات/` | 2 | 32.0 | 0 | 15 Excel shortcuts (`6.1 MB`) + pro printing (`25.9 MB`) | Merged into Excel library |

*Duplicate candidates flagged inside `odoo/`:* Two copies of `What Is ERP System _ Odoo ERP ... _kamahTech(360P).mp4` (`6.19 MB` and `12.98 MB`, differing by one extra space before `_kamahTech`).
*Bonus standalone local MP4:* `skils MegaStat/شرح تحميل إضافة الميقاستات على برنامج الإكسل I إحصاء 110 I جامعة الملك عبدالعزيز.mp4` grounds `excel-statistics-and-megastat-addin`.

---

## 6. How This Library Maps to the 21 `excel-agent-skills`

| Domain | Video Evidence Powering It | Mapped Skills |
| :--- | :--- | :--- |
| **D1: Company UI & Core Craft** | `1,987` Shortcuts/Printing + `82` Data Entry + App Shell/Login videos (`pIh0dzyz2bw`, `0ahYoy5L3ec`, `1U5NdPD9Kac`) | `excel-company-interface-app-shell`, `excel-ribbon-buttons-and-shortcuts`, `excel-spreadsheet-design-and-themes`, `excel-printing-pdf-and-page-setup`, `excel-forms-data-entry-and-validation` |
| **D2: Macros, VBA & Automation** | `1,482` Apps Script/VBA/Automation + `1,798` `VBA` matches + `22` Office Scripts/Power Automate videos | `excel-macro-recorder-and-no-code-automation`, `excel-vba-core-and-error-handling`, `excel-vba-userforms-and-crud-apps`, `excel-office-scripts-and-power-automate` |
| **D3: Formulas, Cleaning, PQ & Stats** | `3,973` Formulas + `886` Cleaning + `579` Power Query + `364` Stats + local MegaStat MP4 | `excel-formulas-dynamic-arrays-and-lambda`, `excel-data-cleaning-and-tables`, `excel-power-query-etl-and-m-code`, `excel-statistics-and-megastat-addin` |
| **D4: Dashboards, Charts & Micro-UX** | `440` Pivot/Data Model + `601` Charts + `207` Dashboards + Slicer Camouflage & McKinsey Visuals | `excel-pivot-tables-data-model-and-dax`, `excel-charts-visuals-and-mckinsey-graphics`, `excel-interactive-dashboards-and-micro-ux` |
| **D5: Business Apps, Sheets & AI/Py** | `988` Finance/Biz + `1,001` Accounting + `3,651` ERP/Odoo/Zoho + `120` MP4s + `1,358` Sheets + `293` AI/Py | `excel-accounting-inventory-pos-and-hr-apps`, `excel-erp-odoo-zoho-migration-and-bridge`, `excel-google-sheets-and-apps-script`, `excel-ai-copilot-python-and-openpyxl` |

See [`../guides/SKILLS_ARCHITECTURE_MATRIX.md`](../guides/SKILLS_ARCHITECTURE_MATRIX.md) and [`../guides/EXCEL_IDEAS_ENCYCLOPEDIA.md`](../guides/EXCEL_IDEAS_ENCYCLOPEDIA.md) for the complete operational mapping.
