# Top 500 Video Chapters Synthesis (`excel-agent-skills` v1.5)

> **Evidence Base (Sanitized Metadata & Official Chapters Only):** From **`22,742`** unique videos across the 3 master catalogs (`16,741` pure Excel + `1,273` Google Sheets + `4,734` ERP/Odoo/Zoho/Accounting/Data Entry), **`500`** top chapter-rich videos (**`481`** with `>= 3` timestamped chapters — **`96.2%`**) were fetched via official `YouTube Data API v3` (`videos.list`, **10 quota units**), yielding **`5,417`** real chapter headings across **27 specialist skill buckets**.
>
> **Transparency Disclosure:** YouTube Data API v3 does **not** permit downloading third-party captions (`captions.download` returns `403`) or inspecting video frames. Every finding below is derived strictly from official video titles, tags, stats, and creator-published timestamped chapter headings — zero copyrighted full descriptions are redistributed.

---

## 1. Global Formula, Tool & Feature Frequency Across `5,417` Chapter Headings

| Rank | Term / Feature | Mentions | Rank | Term / Feature | Mentions | Rank | Term / Feature | Mentions |
| :-: | :--- | ---: | :-: | :--- | ---: | :-: | :--- | ---: |
| 1 | `QUERY` | **228** | 2 | `FILTER` | **124** | 3 | `VLOOKUP` | **95** |
| 4 | `ODOO` | **79** | 5 | `ALL` | **73** | 6 | `DROP` | **72** |
| 7 | `MATCH` | **65** | 8 | `XLOOKUP` | **61** | 9 | `SORT` | **56** |
| 10 | `POWER AUTOMATE` | **53** | 11 | `SLICER` | **51** | 12 | `ERP` | **51** |
| 13 | `POWER PIVOT` | **39** | 14 | `INDEX` | **37** | 15 | `DAX` | **35** |
| 16 | `CALCULATE` | **33** | 17 | `LET` | **31** | 18 | `OFFICE SCRIPTS` | **31** |
| 19 | `TAKE` | **29** | 20 | `GROUPBY` | **28** | 21 | `UNIQUE` | **26** |
| 22 | `SEND` | **24** | 23 | `LAMBDA` | **21** | 24 | `SUMIFS` | **19** |
| 25 | `DATA MODEL` | **19** | 26 | `FLASH FILL` | **18** | 27 | `TIMELINE` | **15** |
| 28 | `HISTOGRAM` | **15** | 29 | `SWITCH` | **14** | 30 | `SOLVER` | **14** |
| 31 | `USERFORM` | **13** | 32 | `MAP` | **12** | 33 | `UNPIVOT` | **12** |
| 34 | `HLOOKUP` | **11** | 35 | `PIVOTBY` | **11** | 36 | `GOAL SEEK` | **10** |
| 37 | `VSTACK` | **10** | 38 | `TEXTSPLIT` | **9** | 39 | `OFFSET` | **9** |

---

## 2. Per-Skill Corpus Prevalence & Top Verified Chapter-Rich Videos

| Skill Bucket | Corpus (`EN` / `AR`) | Fetched | Chapters | Top Mined Techniques | Top Reference Video |
| :--- | ---: | ---: | ---: | :--- | :--- |
| `typography-fonts` | **810** (692 / 118) | 19 | 204 | `SORT` (13), `MATCH` (6), `FILTER` (3), `SLICER` (2) | [Excel Conditional Formatting with Formula - H](https://www.youtube.com/watch?v=XHT4paRaY4g) (1,291,135v) |
| `color-theory` | **773** (539 / 234) | 19 | 170 | `DROP` (7), `ALL` (4), `QUERY` (3), `LET` (2) | [Complete Excel Tutorial for Data Analysis in ](https://www.youtube.com/watch?v=7QNgqq154gE) (1,592,981v) |
| `alerts-notifications` | **259** (214 / 45) | 19 | 246 | `SEND` (14), `FILTER` (8), `POWER AUTOMATE` (7), `ODOO` (5) | [Share Your Screen in Teams: Desktop or Window](https://www.youtube.com/watch?v=BZ3JUjtywh0) (2,144,726v) |
| `company-interface` | **3,142** (2,152 / 990) | 19 | 254 | `POWER AUTOMATE` (15), `ALL` (6), `QUERY` (6), `FILTER` (3) | [How To Create A Powerful Point Of Sale (POS) ](https://www.youtube.com/watch?v=C-jw10s8esw) (9,349,774v) |
| `ribbon-shortcuts` | **5,221** (4,172 / 1,049) | 19 | 275 | `QUERY` (9), `DROP` (6), `FILTER` (4), `OFFSET` (4) | [✅ Top 30 Excel Tips and Tricks in Just 30 Min](https://www.youtube.com/watch?v=JCPpfGmzVkk) (5,155,801v) |
| `spreadsheet-design` | **1,868** (1,234 / 634) | 19 | 219 | `QUERY` (21), `TIMELINE` (10), `DROP` (8), `FILTER` (7) | [Introduction to Pivot Tables, Charts, and Das](https://www.youtube.com/watch?v=g530cnFfk8Y) (3,283,910v) |
| `printing-pdf` | **2,863** (2,335 / 528) | 19 | 191 | `DROP` (7), `FILTER` (6), `ALL` (5), `QUERY` (4) | [How to Compare Two Excel Sheets (and find the](https://www.youtube.com/watch?v=8Ou_wfzcKKk) (846,463v) |
| `forms-data-entry` | **7,424** (6,164 / 1,260) | 19 | 218 | `VLOOKUP` (27), `MATCH` (24), `FILTER` (20), `XLOOKUP` (13) | [Excel IF Formula: Simple to Advanced (multipl](https://www.youtube.com/watch?v=KkTaQ5OjAGc) (4,022,702v) |
| `macro-recorder` | **1,207** (1,127 / 80) | 19 | 208 | `QUERY` (36), `OFFICE SCRIPTS` (13), `POWER AUTOMATE` (9), `DROP` (2) | [How to easily automate boring Excel tasks wit](https://www.youtube.com/watch?v=L4BuUzccLpo) (1,804,652v) |
| `vba-core` | **3,449** (3,021 / 428) | 19 | 226 | `LAMBDA` (15), `SORT` (6), `DROP` (5), `UNIQUE` (4) | [Interactive Excel Dashboards & ONE CLICK Upda](https://www.youtube.com/watch?v=K74_FNnlIF8) (10,499,579v) |
| `vba-userforms` | **2,701** (2,467 / 234) | 19 | 266 | `SORT` (7), `FILTER` (6), `VLOOKUP` (5), `DROP` (5) | [Stock Control Sheet In Excel - Inventory Mana](https://www.youtube.com/watch?v=Cs7OVqDaLqg) (2,300,198v) |
| `office-scripts` | **400** (385 / 15) | 19 | 128 | `OFFICE SCRIPTS` (16), `POWER AUTOMATE` (15), `QUERY` (9), `ALL` (6) | [Python vs Excel vs SQL vs Power BI - Which To](https://www.youtube.com/watch?v=FjVSnnFEVs4) (508,455v) |
| `formulas-lambda` | **1,655** (1,101 / 554) | 19 | 192 | `VLOOKUP` (39), `XLOOKUP` (31), `MATCH` (23), `FILTER` (18) | [اتعلم اكسل من الصفر للمبتدئين - حلقه 2: ازاي ](https://www.youtube.com/watch?v=XcuXLqLNJCY) (2,364,549v) |
| `data-cleaning` | **3,071** (2,459 / 612) | 19 | 209 | `DAX` (23), `POWER PIVOT` (18), `DROP` (11), `DATA MODEL` (10) | [Pivot Table Excel - Step-by-Step Tutorial](https://www.youtube.com/watch?v=dvbLrwD2SpA) (2,258,270v) |
| `power-query` | **1,713** (1,394 / 319) | 19 | 196 | `QUERY` (84), `POWER PIVOT` (8), `MERGE QUERIES` (3), `ALL` (3) | [How to use Microsoft Power Query](https://www.youtube.com/watch?v=0aeZX1l4JT4) (3,458,651v) |
| `statistics-megastat` | **494** (417 / 77) | 19 | 151 | `HISTOGRAM` (15), `SOLVER` (14), `CALCULATE` (12), `GOAL SEEK` (9) | [Excel Solver: Solve What Goal Seek Can’t](https://www.youtube.com/watch?v=dRm5MEoA3OI) (1,222,899v) |
| `pivot-dax` | **1,764** (1,531 / 233) | 19 | 210 | `GROUPBY` (12), `SLICER` (11), `DAX` (11), `FILTER` (9) | [Interactive Excel Dashboards with Power Query](https://www.youtube.com/watch?v=TK0CJBaqvnY) (701,541v) |
| `charts-mckinsey` | **1,420** (1,208 / 212) | 19 | 257 | `DOUGHNUT` (6), `FILTER` (4), `PANDAS` (3), `QUERY` (2) | [Python in Excel Tutorial for Beginners (=PY, ](https://www.youtube.com/watch?v=FbBXtqtRnWU) (1,983,748v) |
| `dashboards` | **1,253** (1,082 / 171) | 19 | 196 | `SLICER` (23), `FILTER` (4), `SWITCH` (3), `SORT` (3) | [Interactive Excel Project Management Dashboar](https://www.youtube.com/watch?v=5qtSioTE2wY) (2,395,906v) |
| `corporate-accounting` | **522** (96 / 426) | 19 | 236 | `USERFORM` (7), `QUERY` (2), `ALL` (1), `FILTER` (1) | [المحاسبه الماليه - تمرين شامل (1) علي التسجيل](https://www.youtube.com/watch?v=nfc5lN1jpi4) (788,943v) |
| `data-entry-ops` | **55** (32 / 23) | 19 | 97 | `QUERY` (5), `TABLE.BUFFER` (5), `FLASH FILL` (2), `FILTER` (2) | [Data Entry Complete Tutorial in Computer - Ho](https://www.youtube.com/watch?v=eiCARc7OZyw) (1,350,670v) |
| `pos-inventory-hr` | **2,155** (1,772 / 383) | 19 | 248 | `ODOO` (14), `ALL` (6), `QUERY` (5), `FILTER` (4) | [Create This Restaurant Touchscreen Point Of S](https://www.youtube.com/watch?v=1xyvioUP8Ls) (1,485,830v) |
| `erp-odoo-zoho` | **3,989** (3,187 / 802) | 19 | 223 | `ODOO` (58), `ERP` (44), `QUERY` (7), `ZOHO` (7) | [What is SAP? - SAP tutorial for beginners - L](https://www.youtube.com/watch?v=JjrcxsniXvc) (1,345,810v) |
| `financial-modeling` | **1,445** (1,314 / 131) | 19 | 103 | `QUERY` (10), `POWER AUTOMATE` (7), `NPV` (5), `FILTER` (4) | [دليلك لتعلم الاكسل من الصفر حتى الاحتراف في ف](https://www.youtube.com/watch?v=tih6OulII8Q) (17,801,741v) |
| `google-sheets` | **2,763** (2,209 / 554) | 19 | 234 | `FILTER` (5), `ALL` (4), `OFFSET` (4), `QUERY` (3) | [SUPER EASY Excel Data Entry Form (NO VBA)](https://www.youtube.com/watch?v=cNpFB8M1-dI) (2,213,190v) |
| `ai-copilot-python` | **1,127** (1,025 / 102) | 19 | 198 | `ALL` (4), `TAKE` (1), `SORT` (1), `FILTER` (1) | [Bring ChatGPT INSIDE Excel to Solve ANY Probl](https://www.youtube.com/watch?v=kQPUWryXwag) (3,038,587v) |
| `audit-mcp` | **240** (161 / 79) | 6 | 52 | `UNIQUE` (3), `QUERY` (2), `GROUPBY` (1), `CALCULATE` (1) | [How to use Python in Excel - Demo + My Review](https://www.youtube.com/watch?v=whzmtv9qfIQ) (149,824v) |

---

## 3. Concrete Chapter Sequences Extracted for Priority `v1.5` Skill Upgrades

### `typography-fonts` (810 corpus videos · 204 chapter headings)

- **[Excel Conditional Formatting with Formula - Highlight Rows based on a cell val](https://www.youtube.com/watch?v=XHT4paRaY4g)** — Leila Gharani (`1,291,135` views, `12` chapters)
  - *Key chapters:* 00:00 Highlight rows based on a cell value in Excel · 00:31 The example: highlight salaries above a threshold · 01:03 New rule: use a formula to determine which cells to format · 01:48 Key rule: write the formula for the first cell · 02:53 Why it highlights nothing (or everything) · 03:34 The grid trick to test your formula · 04:28 Update the rule with Manage Rules · 05:35 Highlight entire rows
- **[Four SMART Ways to use Custom Formatting instead of Conditional Formatting in ](https://www.youtube.com/watch?v=tGY70sdpaLc)** — Leila Gharani (`1,203,242` views, `12` chapters)
  - *Key chapters:* 00:00 Custom formatting vs conditional formatting · 00:54 Why custom formatting is faster (40,000-row test) · 04:19 The 4 sections of a custom number format · 04:52 Number placeholders: # and 0 · 05:14 Add text to numbers (the value stays a number) · 07:11 Hide zeros with custom formatting · 08:18 Insert up and down arrow symbols · 09:24 Show variances as up and down arrows
- **[How to Use Excel Checkboxes - Interactive Checklists & Reports](https://www.youtube.com/watch?v=Jj1iJSnXEG8)** — Leila Gharani (`1,021,839` views, `11` chapters)
  - *Key chapters:* 00:00 How to use checkboxes in Excel · 00:29 Create a checklist with checkboxes · 00:45 Show the Developer tab · 01:06 Insert a Form Control checkbox · 01:43 Copy checkboxes down a list · 02:10 Use the checkbox result · 02:41 Link a checkbox to a cell (TRUE/FALSE) · 03:26 Why copied checkboxes keep the same link
- **[How to Make an Automated Data Entry Form in Excel (Step-by-Step Tutorial)](https://www.youtube.com/watch?v=qABzZRI4mEY)** — Kevin Stratvert (`765,254` views, `20` chapters)
  - *Key chapters:* 00:00 - Introduction · 00:30 - Insert a Logo · 01:37 - Build the Form Layout · 03:16 - Format the Form · 05:25 - Add a Place Order Button · 06:42 - Insert Checkboxes · 07:31 - Show Quantity Field Only When Checked · 11:56 - Create a Dropdown for Delivery Method

### `color-theory` (773 corpus videos · 170 chapter headings)

- **[Complete Excel Tutorial for Data Analysis in 4 Hours (with FREE Files)](https://www.youtube.com/watch?v=7QNgqq154gE)** — Chandoo (`1,592,981` views, `5` chapters)
  - *Key chapters:* 00:00 -  How to use Excel · 14:36 - Power Query and Data Management · 49:27 - Excel formulas & functions · 1:53:39 - Excel Pivot Tables, Slicers & Charts · 2:42:47 - Excel portfolio project
- **[Compare Two Columns in Excel (for Matches & Differences)](https://www.youtube.com/watch?v=fVut66RTIWQ)** — TrumpExcel (`1,556,141` views, `6` chapters)
  - *Key chapters:* 00:00 Intro · 01:04 Compare and highlight values that are in both the columns (using conditional formatting) · 01:42 Compare and highlight values that are in one column and not in the other column · 02:17 Find names that are in column 1 and not in column 2 (using VLOOKUP) · 04:05 Lookup and get matching data point · 04:37 Pull matching data point when there is a partial match
- **[How to Sum Cells by Color in Excel (Get it to update automatically)](https://www.youtube.com/watch?v=OrAvtXI8zVw)** — Leila Gharani (`422,803` views, `13` chapters)
  - *Key chapters:* 00:00 Sum cells by color with a VBA function · 00:20 How the SumColor formula should work · 01:12 Open the VBA editor and insert a module · 01:25 Function procedure instead of Sub · 02:41 Loop through the range with For Each · 03:14 Find the color code in the Immediate Window · 04:43 Test with a fixed color · 05:01 Make the color selection dynamic
- **[10 awesome things you can do in Excel - WITHOUT any formulas or pivots](https://www.youtube.com/watch?v=W1QhTQCasb4)** — Chandoo (`283,067` views, `12` chapters)
  - *Key chapters:* 0:00 - Introduction & topic overview · 2:00 - Overview of the sample data · 2:29 - Extract initials from names · 4:03 - Totals for filtered values · 6:40 - Compare two lists · 7:35 - Frequency distribution analysis · 9:45 - Running totals · 11:02 - Currency exchange rate conversion

### `alerts-notifications` (259 corpus videos · 246 chapter headings)

- **[Share Your Screen in Teams: Desktop or Window?](https://www.youtube.com/watch?v=BZ3JUjtywh0)** — Leila Gharani (`2,144,726` views, `14` chapters)
  - *Key chapters:* 00:00 What you see isn't what your audience sees · 02:13 Share options: desktop, window or PowerPoint · 03:18 Sharing your desktop on a big monitor · 04:46 Fix tiny text: change display scaling · 05:48 Zoom in with Windows Magnifier · 06:37 Sharing a single window · 07:03 Make the window smaller so it's readable · 08:45 Downside: Excel dialogs and formula tips go missing
- **[Excel Hack: Send Emails with One Formula (No VBA)](https://www.youtube.com/watch?v=WBHKxZUYn34)** — Leila Gharani (`1,441,221` views, `11` chapters)
  - *Key chapters:* 00:00 Send emails from Excel with a formula · 00:41 Example: a different email for each result · 02:05 Helper columns with IF, TRIM and LEFT · 03:02 The mailto syntax Excel needs · 04:22 Create an email link with HYPERLINK · 05:29 Add a subject line · 06:27 Add a Cc recipient · 06:58 Add body text
- **[How to use Microsoft Planner - Complete Guide - Add to Teams](https://www.youtube.com/watch?v=nn0S9KPbN84)** — Leila Gharani (`1,239,327` views, `21` chapters)
  - *Key chapters:* 00:00 What Microsoft Planner is · 01:21 Open Planner from the web · 02:02 Create a plan · 02:24 Share with a group, or make it public or private · 03:41 What buckets are and how to set them up · 04:41 What Planner isn't built for · 05:21 Create and assign a task · 06:22 Labels, progress, priority and dates
- **[How to Import Emails From OUTLOOK to EXCEL & why you want to do that!](https://www.youtube.com/watch?v=apBglZR9W60)** — Leila Gharani (`1,231,055` views, `10` chapters)
  - *Key chapters:* 00:00 Import emails from Outlook to Excel · 00:46 The goal: import one Outlook folder · 01:06 Connect with Get Data, From Microsoft Exchange · 01:49 Pick the Mail table (or Calendar, People, Tasks) · 02:29 Filter to one folder with Folder Path · 02:58 What you get: sender, recipients, dates, body · 04:29 Expand the sender and keep the columns you need · 05:01 Load the emails to an Excel table

### `spreadsheet-design` (1,868 corpus videos · 219 chapter headings)

- **[Introduction to Pivot Tables, Charts, and Dashboards (Part 2)](https://www.youtube.com/watch?v=g530cnFfk8Y)** — Excel Campus - Jon (`3,283,910` views, `12` chapters)
  - *Key chapters:* 00:00 Introduction · 00:39 Creating a duplicate pivot table · 03:18 Average unit price · 04:25 Count of orders · 04:52 Blank rows · 05:52 Refresh pivot table · 06:25 Calculate revenue percentage · 07:27 Whos selling in categories
- **[Advanced Pivot Table Techniques (to achieve more in Excel)](https://www.youtube.com/watch?v=yHzT_BUggQk)** — Leila Gharani (`2,374,153` views, `13` chapters)
  - *Key chapters:* 00:00 Advanced Pivot Table tips and tricks · 00:30 Adjust the PivotTable field list layout · 01:26 Create multiple reports with one click (Show Report Filter Pages) · 02:37 Double-click to drill down into details · 03:07 Add data bars to Pivot Tables · 03:51 Stop column widths from changing on refresh · 04:30 Create calculated fields · 05:37 Show the difference between columns (Show Values As)
- **[Create a Pivot Table from Multiple Sheets in Excel - Comprehensive Tutorial!](https://www.youtube.com/watch?v=Yv7QBZXEDDc)** — Leila Gharani (`2,001,365` views, `12` chapters)
  - *Key chapters:* 00:00 Two ways to build a pivot table from multiple sheets · 01:28 Method 1: Combine sheets with the same columns · 02:00 Turn each sheet into an Excel Table · 02:39 Load the tables to Power Query · 03:24 Duplicate the query for the second table · 04:03 Append the tables into one query · 05:03 Load the combined data to a pivot table · 05:22 Add a Store column to filter by store
- **[How to Create Drop Down Lists in Cells - The Complete Excel Guide](https://www.youtube.com/watch?v=KGnvCKiOLM0)** — Excel Campus - Jon (`1,943,365` views, `5` chapters)
  - *Key chapters:* 00:00 Introduction · 00:13 How to Create Drop Down Lists in Cells · 01:06 How to Create a Drop-down (Data Validation) List · 01:25 Drop-down List from Comma Separated Values · 01:40 Drop-down List from a Range of Values

### `charts-mckinsey` (1,420 corpus videos · 257 chapter headings)

- **[Python in Excel Tutorial for Beginners (=PY, pandas, Charts)](https://www.youtube.com/watch?v=FbBXtqtRnWU)** — Leila Gharani (`1,983,748` views, `17` chapters)
  - *Key chapters:* 00:00 Python in Excel is here · 00:40 Find Python in the Formulas tab · 01:00 Two ways to enter Python mode (=PY) · 01:32 Send your data to Python as a DataFrame · 02:43 Python object vs Excel values · 03:43 Get quick insights with describe · 05:11 Name your DataFrame · 06:26 Sum and average with pandas
- **[Excel Charts and Graphs Tutorial](https://www.youtube.com/watch?v=eHtZrIb0oWY)** — Kevin Stratvert (`1,572,775` views, `21` chapters)
  - *Key chapters:* 00:00 Introduction · 00:29 Insert chart · 03:50 Modify chart selection · 04:31 Avoid totals in charts · 04:56 Select non-contiguous data · 05:34 Change chart type · 06:06 Chart shortcut keys · 07:49 Chart titles
- **[Pictogram Charts in Excel: Add Icons to Bars [Rounded + Dynamic]](https://www.youtube.com/watch?v=8g9DK5noi1s)** — Leila Gharani (`1,326,175` views, `14` chapters)
  - *Key chapters:* 00:00 Pictogram bar chart with icons in Excel · 00:44 Set up the data · 01:37 Build an overlapping bar chart · 04:11 Round the bar edges with a shape · 05:00 Paste the shape into the bars · 05:51 Add the data label at the inside base · 06:55 Insert icons · 08:07 Make the icon move with the data
- **[Excel Charts & Graphs Tutorial for Beginners](https://www.youtube.com/watch?v=DAU0qqh_I-A)** — Leila Gharani (`1,237,317` views, `15` chapters)
  - *Key chapters:* 00:00 Excel charts and graphs: the basics · 00:28 Insert a chart and use Recommended Charts · 00:53 Add data with Select Data · 02:48 Insert a chart with Alt+F1 and set a default · 03:34 Add chart elements with the + button · 05:04 Open the format pane with Ctrl+1 · 05:31 Reverse the category order · 06:01 Change the gap width

### `data-cleaning` (3,071 corpus videos · 209 chapter headings)

- **[Pivot Table Excel - Step-by-Step Tutorial](https://www.youtube.com/watch?v=dvbLrwD2SpA)** — Kevin Stratvert (`2,258,270` views, `16` chapters)
  - *Key chapters:* 0:00 - Introduction · 0:11 - Prepare Data for a Pivot Table · 0:26 - Insert a Table (Optional) · 0:49 - Insert a Pivot Table · 1:33 - Explore Pivot Table Fields · 1:52 - Analyze Sales Data with Pivot Tables · 2:16 - Summarize Values (Sum, Max, Count) · 3:17 - Sort and Organize Data
- **[10 Super Neat Ways to Clean Data in Excel](https://www.youtube.com/watch?v=e0TfIbZXPeA)** — TrumpExcel (`1,930,769` views, `10` chapters)
  - *Key chapters:* 0:00 Get Rid of Extra Spaces (leading, trailing, and extra spaces between words) · 1:20 Select and remove All Blank Cells/rows · 2:38 Convert Numbers Stored as Text into Numbers · 5:00 Remove Duplicates cells/records · 7:21 Highlight cells that contain Errors · 9:24 Change Text to Lower/Upper/Proper Case to make it all consistent · 10:54 Parse Data Using Text to Column · 13:15 Spell Check (using a keyboard shortcut)
- **[You Don't Know ! Proper Use of PIVOT TABLE in Excel - Pivot Table Tutorial](https://www.youtube.com/watch?v=yI5uaQXz-nw)** — Deepak EduWorld (`1,606,603` views, `17` chapters)
  - *Key chapters:* 00:00 Intro · 01:20 How To Create Pivot Table · 04:14 Pivot Table Report 1 · 08:24 Pivot Table Report 2 · 11:55 How To Apply Formulas in Pivot Table · 12:59 Set Zero Value For Blank Cells · 13:49 Show and Hide Grand Totals · 14:45 Pivot Table Report 3
- **[Create SMART Drop Down Lists in Excel (with Data Validation)](https://www.youtube.com/watch?v=FRiFfKb_B_A)** — Leila Gharani (`1,106,520` views, `13` chapters)
  - *Key chapters:* 00:00 Drop-down lists and validation rules overview · 01:24 Create a drop-down list with Data Validation · 02:48 Use a cell range as the list source · 03:38 Why new items don't show up in the list · 04:09 Insert rows inside the range to add items · 05:17 Turn the list into an Excel Table (Ctrl+T) · 06:43 Table references in Data Validation need INDIRECT · 08:05 Add an input message and error alert

### `pivot-dax` (1,764 corpus videos · 210 chapter headings)

- **[Interactive Excel Dashboards with Power Query and Power Pivot  - FREE Download](https://www.youtube.com/watch?v=TK0CJBaqvnY)** — MyOnlineTrainingHub (`701,541` views, `8` chapters)
  - *Key chapters:* 0:00 Introduction · 2:46 Dashboard File Setup & Get Data · 10:47 Get Dimension Tables (Power Pivot) · 16:21 Build PivotTables & Charts · 33:07 Sparklines · 42:46 Slicers · 49:29 Automatic Updates · 51:49 Outro
- **[5 Advanced PivotTable Techniques](https://www.youtube.com/watch?v=du5DJDHRrVk)** — Computergaga (`620,070` views, `6` chapters)
  - *Key chapters:* 00:00 Video introduction · 00:44 - Grouping fields by month and year · 02:12 - Showing data as a percentage of total · 03:43 - Using Slicers · 06:15 - Creating a calculated field · 08:50 - Applying Conditional Formatting to a PivotTable
- **[Learn Excel Pivot Tables in 10 Minutes - A complete beginner's tutorial](https://www.youtube.com/watch?v=aofsdpjvK7w)** — Chandoo (`518,062` views, `12` chapters)
  - *Key chapters:* 0:00 - Introduction · 1:24 - Making your first pivot table · 2:33 - Total Sales by Sales Person - Report 1 · 3:40 - Sales by Person & Geography - Report 2 · 4:34 - Sales by Person with Geography Filter - Report 3 · 5:04 - Top 10 Products with Sales - Value Filter - Report 4 · 6:04 - Interactive Reports with Pivots - Report 5 · 7:00 - Pivot Charts
- **[Smart Excel Pivot Table Trick - Choose Your KPI from Slicer (Excel Dashboard w](https://www.youtube.com/watch?v=Q3YY1Ue9j-k)** — Leila Gharani (`488,543` views, `9` chapters)
  - *Key chapters:* 00:00 Choose your KPI from a slicer in Excel · 00:51 Add the data to the Data Model · 01:23 Create DAX measures: COUNTROWS, DISTINCTCOUNT and SUM · 03:08 Build a disconnected table for the slicer · 04:33 Capture the slicer selection with VALUES · 05:22 Fix the multiple values error with HASONEVALUE · 06:40 Switch KPIs with the SWITCH function · 09:18 Insert the pivot chart and slicer

### `dashboards` (1,253 corpus videos · 196 chapter headings)

- **[Interactive Excel Project Management Dashboard - FREE Download](https://www.youtube.com/watch?v=5qtSioTE2wY)** — MyOnlineTrainingHub (`2,395,906` views, `11` chapters)
  - *Key chapters:* 0:00 Introduction & Dashboard Overview · 1:34 Dashboard File Structure & Data · 4:13 Project Summary PivotTable · 7:50 Task Progress Bar Charts · 11:45 Task Progress Doughnut Charts · 14:56 Set Color Scheme · 16:35 Budget Progress Charts · 21:58 Slicers
- **[Secrets to Building Excel Dashboards in Under 15 Minutes & UPDATES with 1 CLIC](https://www.youtube.com/watch?v=9p6tWCHbtPQ)** — MyOnlineTrainingHub (`1,837,068` views, `7` chapters)
  - *Key chapters:* 0:00 Introduction · 0:26 Dashboard File & Data Overview · 1:38 Data Analysis & Charts · 6:09 Slicer · 10:22 Dynamic Legend · 11:35 Automatic Updating · 12:56 Outro
- **[Full Project in Excel with Interactive Dashboard - Excel Project - Excel Proje](https://www.youtube.com/watch?v=XeWfLNe3moM)** — Data Tutorials (`1,048,429` views, `14` chapters)
  - *Key chapters:* 00:00 Introduction · 01:03 Project Intro · 02:27 Requirement Gathering · 04:39 Stakeholders in Project · 05:50 Metadata · 07:19 Data Cleaning · 12:15 Data Processing · 15:03 Data Analysis
- **[Create INTERACTIVE Excel Dashboards With Option Buttons - How to use Radio But](https://www.youtube.com/watch?v=oSTgFUiRDGI)** — Leila Gharani (`641,838` views, `13` chapters)
  - *Key chapters:* 00:00 Switch charts with radio buttons in Excel · 00:14 The sales data and the prep table plan · 00:42 Insert option buttons from the Developer tab · 02:16 Separate sets of option buttons with a Group Box · 02:59 Link the option buttons to a cell · 04:07 Pull the selected data with FILTER · 05:01 Turn the button number into a name with SWITCH · 06:36 Insert and format the bar chart

### `financial-modeling` (1,445 corpus videos · 103 chapter headings)

- **[دليلك لتعلم الاكسل من الصفر حتى الاحتراف في فيديو واحد!](https://www.youtube.com/watch?v=tih6OulII8Q)** — Nology - نولوجي (`17,801,741` views, `0` chapters)
- **[أهم 18 معادلة في الاكسيل تجعل منك محترف في الاكسيل...استعد للانترفيو](https://www.youtube.com/watch?v=_L9slZJyCpI)** — دروس  hr  أونلاين (`529,413` views, `0` chapters)
- **[برنامج محاسبه مجاني بالاكسيل VBA](https://www.youtube.com/watch?v=XGnSPA_rUxQ)** — link linkat (`482,267` views, `0` chapters)
- **[شرح تصميم يومية مخازن علي الاكسل  -  مراجعة المخازن  - تصميم برنامج مخازن](https://www.youtube.com/watch?v=Jff36C3iSbI)** — Mahmoud Hamouda (`433,826` views, `0` chapters)

### `data-entry-ops` (55 corpus videos · 97 chapter headings)

- **[Data Entry Complete Tutorial in Computer - How to do Data Entry Job](https://www.youtube.com/watch?v=eiCARc7OZyw)** — Rayhan Tanjim (`1,350,670` views, `0` chapters)
- **[Excel Chart Animation in PowerPoint 🔥Speedometer🔥](https://www.youtube.com/watch?v=5jzp4M_Knrg)** — One Skill PPT (`241,251` views, `13` chapters)
  - *Key chapters:* 00:00 - Intro · 00:27 - Fonts & Colors · 02:09 - Creating a Gauge Chart · 03:00 - Customizing the Chart · 04:15 - Automating the Chart · 05:08 - Creating Chart Stripes · 09:09 - Designing the Chart Arrow · 11:04 - Adjusting the Rotation Center
- **[Excel Speedometer Charts - How to build them and why YOU SHOULDN'T!](https://www.youtube.com/watch?v=-uONzlicrnU)** — MyOnlineTrainingHub (`96,014` views, `5` chapters)
  - *Key chapters:* 0:00 How to Build Excel Speedometer Charts · 0:18 Building Excel Speedometer Charts · 5:48 Dynamic Chart Label · 6:33 The Problem with Speedometer Charts · 7:16 Alternatives to Speedometer Charts
- **[How To Make An Excel Speedometer (GAUGE) Chart](https://www.youtube.com/watch?v=N0doZFAf77w)** — Excel Campus - Jon (`73,459` views, `5` chapters)
  - *Key chapters:* 00:00 Introduction · 01:15 Alternative - Boring Gauge · 01:51 Explaining Source Data · 02:44 Building the Chart · 10:22 Conclusion

### `statistics-megastat` (494 corpus videos · 151 chapter headings)

- **[Excel Solver: Solve What Goal Seek Can’t](https://www.youtube.com/watch?v=dRm5MEoA3OI)** — Leila Gharani (`1,222,899` views, `10` chapters)
  - *Key chapters:* 00:00 What Excel Solver does · 00:15 Goal Seek vs. Solver: when to use which · 01:49 How to activate the Solver Add-in · 03:00 Set the objective and the cells to change · 04:27 Add constraints (whole numbers, min and max values) · 05:41 Solving methods: GRG Nonlinear, Simplex LP, Evolutionary · 06:35 Keep the Solver solution (your formulas stay intact) · 07:01 Example 2: Allocate a budget across projects
- **[How to Make a Histogram in Excel](https://www.youtube.com/watch?v=yh5ihdHwmTk)** — Excel Tutorials by EasyClick Academy (`1,084,380` views, `5` chapters)
  - *Key chapters:* 0:00 Intro · 0:43 How to Make a Histogram in Excel · 1:07 How to Adjust the Histogram · 1:45 How to Amend the Histogram Itself · 3:26 How to Change the Style and Design of the Histogram
- **[Forecasting in Excel with Seasonality (Forecast Sheet)](https://www.youtube.com/watch?v=j22tLUQQDh4)** — Leila Gharani (`996,816` views, `8` chapters)
  - *Key chapters:* 00:00 How to forecast in Excel with seasonality · 00:37 Example: spot seasonality in sales data · 01:24 How to create a Forecast Sheet in Excel · 02:05 How to set the forecast start and end date · 02:44 How to set seasonality in a forecast · 03:34 Forecast vs actual sales and confidence bounds · 04:33 How FORECAST.ETS works in Excel · 04:54 Forecast data requirements and missing values
- **[How To Create A Histogram in Excel (& change the bin size)](https://www.youtube.com/watch?v=_nUhGuWkSzE)** — Leila Gharani (`549,032` views, `7` chapters)
  - *Key chapters:* 00:00 When to use a histogram chart · 00:51 Histogram example: salary distribution · 01:14 Create a histogram in Excel from scratch · 01:32 Change the bin width · 02:20 Set overflow and underflow bins · 02:56 Add data labels and clean up the chart · 03:14 The histogram updates automatically
