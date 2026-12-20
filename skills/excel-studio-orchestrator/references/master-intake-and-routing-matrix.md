# Master 10-Dimension Company Discovery Interview & 28-Skill Routing Matrix

Standalone **Excel Agent Skills `v1.3`** reference for **`excel-studio-orchestrator`**. Always execute the **STOP-and-Ask Company Discovery Hard Gate** in the user's own language BEFORE invoking specialist skills or creating any file. Skip ONLY when the user explicitly writes *"use defaults"* / *"just build it"* / *"استخدم الافتراضيات"*.

---

## 1. The 10 Mandatory Company Discovery Dimensions

Never silently assume business type, tax regime, accounting basis, or macro policy. Confirm all 10 dimensions concisely (one scannable message + optional quick Round 2 follow-up of `<= 3` questions for custom schemas):

| # | Dimension | What You MUST Confirm | Safe Default (Only if User Requests Defaults) |
| :-: | :--- | :--- | :--- |
| **1** | **Company Identity, Sector, Size & Branches** | Company name, sector (see 8 presets below), headcount, single site vs. multi-branch/warehouse | Single-branch Trading/Services SME |
| **2** | **Country, Currency, Tax/VAT & Weekend** | Operating country, base + secondary currencies, VAT/sales tax rate & e-invoicing (`ZATCA` / `ETA` / `EU VAT` / none), FY start, weekend (`Fri–Sat` vs `Sat–Sun`) | Match prompt locale; `A4`, Jan FY, `0%` or user-confirmed VAT |
| **3** | **Accounting Standard, Basis & COA** | `IFRS` / `US GAAP` / `SOCPA` / Local cash-book; Accrual vs. Cash; existing Chart of Accounts (`1xxx–5xxx`) or fresh COA; EOSB / depreciation needs | Accrual, 4-digit standard COA (`1xxx–5xxx`), `Dr=Cr` guard |
| **4** | **Users, Roles & Skill Level** | Who uses the workbook (`Owner`, `Accountant`, `Data Entry Clerk`, `Warehouse`, `Viewer`), beginner vs. power-user proficiency | 3 roles (`Admin`, `Accountant`, `DataEntry`) |
| **5** | **Data Entry Volume, Sources & Legacy Files** | Daily/monthly row volume (`<5k`, `5k–100k`, `>1M` -> Data Model), sources (manual typing, barcode, POS, CSV/PDF, WhatsApp/bank), existing messy files | `<50k` rows/yr, `Ctrl+T` Tables + Staging sheet |
| **6** | **Platform, Macros, Web, Mac & OneDrive** | Windows Excel 365 vs. older `2016/2019` vs. macOS vs. Excel for Web / Mobile; OneDrive/SharePoint co-authoring; `.xlsx` no-VBA vs. `.xlsm` VBA vs. Office Scripts / Google Sheets | `.xlsx` (no-VBA) if Web/Mac/shared; `.xlsm` if desktop app |
| **7** | **Language, RTL, Brand Colors & Logo** | Primary/bilingual languages (`EN` / `AR` / both), `LTR` / `RTL` / BiDi, numerals (`0-9` default), corporate HEX colors, font, logo path | Match prompt language, `#F8FAFC` / `#0F172A` / `#185C37`, `Segoe UI` |
| **8** | **Exact Modules & Executive KPIs** | Exact tabs needed (`Home`, `Dashboard`, `GL/TB`, `P&L/BS/CF`, `AR/AP Aging`, `VAT`, `Inventory`, `POS`, `Payroll/EOSB`, `DataEntry`, `QA Queue`) + top 4–8 KPIs | Sector preset modules + 4 Hero KPI tiles |
| **9** | **Security, Passwords, Audit Trail & Backup** | Sheet protection, `xlSheetVeryHidden` UX role gating, immutable change log (`Who/When/Old->New`), backup cadence, reminder that VBA is UX gating (not cryptographic DRM) | Protected input-only forms + `Archive` + `sys_AuditLog` |
| **10** | **Deliverables, Print & Verification** | Output files (`.xlsx`, `.xlsm`, `.bas`, `.osts`, `.csv` UTF-8, `.py`, `.pdf`), paper (`A4` vs `Letter`), 1-page print/PDF pack, Excel COM visual & `Dr=Cr` QA | `.xlsx`/`.xlsm` + A4 PDF pack + COM 0-error verification |

---

## 2. Ready-to-Send Interview Templates (Copy & Adapt!)

### 2A. English Template (10 Crisp Prompts — One Message)
```markdown
Before I design or build your Excel system, please answer these quick questions so everything matches your company (or reply **"use defaults"** + your sector to fast-track):

1. **Company & Size:** Company name, sector (Retail/POS, Trading, Contracting, Manufacturing, Clinic, Restaurant, SaaS/Services, Accounting Firm), team size, and number of branches/warehouses?
2. **Country, Currency & Tax:** Country, currency (single or multi-currency), VAT/tax rate & e-invoice rules (`ZATCA`, `ETA`, EU VAT, none), fiscal year start, and weekend (`Fri–Sat` vs `Sat–Sun`)?
3. **Accounting Basis & COA:** Accrual or Cash basis? Standard (`IFRS` / `US GAAP` / `SOCPA` / simple cash-book)? Do you have an existing Chart of Accounts, or should I build a fresh `1xxx–5xxx` COA?
4. **Users & Skill Level:** Which roles will open the file (`Owner`, `Accountant`, `Data Entry Clerk`, `Warehouse`, `Viewer`) and how comfortable are they with Excel?
5. **Data Entry & Volume:** Estimated rows/month (`<5k`, `5k–100k`, `>1M`), input channels (manual form, barcode scanner, CSV/PDF, bank statements), and any legacy files to import?
6. **Platform & Automation:** Windows Excel 365, Mac, Web, or OneDrive co-authoring? Prefer **No-Macro `.xlsx`**, **Desktop VBA `.xlsm`** (UserForms/Kiosk/Roles), **Office Scripts**, or **Google Sheets**?
7. **Language & Branding:** Language (`EN`, `AR`, or bilingual `EN+AR` with RTL mirroring), Western digits `0-9` (default), brand HEX colors, and logo file if any?
8. **Modules & KPIs:** Exact modules needed (GL/Trial Balance, P&L/BS/CF, AR/AP Aging, Bank Rec, VAT, Inventory, POS, Payroll/EOSB, Data Entry QA, Financial Model) and top 4–6 KPIs?
9. **Security & Audit Trail:** Need role-hidden sheets (`xlSheetVeryHidden`), protected input-only forms, duplicate blockers, and an edit/backup audit log?
10. **Deliverables & Print:** Final files needed (`.xlsx`/`.xlsm`, `.bas` VBA, `.pdf` print pack, UTF-8 CSVs) and paper size (`A4` vs `Letter`)?
```

### 2B. Arabic Template (جاهز للإرسال مباشرةً بالعربية!)
```markdown
قبل أن أبدأ تصميم وبناء نظام الإكسيل لشركتك، أرجو الإجابة باختصار عن الأسئلة التالية لضمان مطابقة النظام لعملك تماماً (أو اكتب **"استخدم الافتراضيات"** مع نوع النشاط للتنفيذ السريع):

1. **الشركة والنشاط:** اسم الشركة، النشاط (تجارة/تجزئة POS، جملة، مقاولات، تصنيع، عيادة، مطعم، خدمات/SaaS، مكتب محاسبة)، عدد الموظفين، وهل لديك فرع واحد أم عدة فروع/مستودعات؟
2. **الدولة والعملة والضريبة:** الدولة، العملة (واحدة أم متعددة)، نسبة الضريبة/VAT ونظام الفوترة الإلكترونية (`ZATCA` / `ETA` / غير ذلك)، بداية السنة المالية، وأيام الإجازة (`جمعة-سبت` أم `سبت-أحد`)؟
3. **المحاسبة وشجرة الحسابات:** أساس الاستحقاق أم النقدي؟ المعيار (`IFRS` / `SOCPA` / دفتر مبسّط)؟ هل لديك شجرة حسابات جاهزة أم ننشئ شجرة قياسية (`1xxx–5xxx`)؟
4. **المستخدمون والمهارات:** من سيستخدم الملف (المالك، المحاسب، مدخل البيانات، أمين المستودع، مراقب فقط) وما مستوى خبرتهم بالإكسيل؟
5. **حجم الإدخال والمصادر:** عدد القيود/الفواتير شهرياً (`<5k` / `5k–100k` / `>1M`)، طريقة الإدخال (نموذج، باركود، ملفات CSV/PDF، كشوف بنكية)، وهل توجد ملفات قديمة للترحيل؟
6. **المنصة والأتمتة:** Windows Excel 365 أم Mac أم Web أم عمل مشترك عبر OneDrive؟ هل تفضل **`.xlsx` بدون ماكرو** أم **`.xlsm` بماكرو VBA** (واجهات UserForm/كشك/صلاحيات) أم **Office Scripts** أم **Google Sheets**؟
7. **اللغة والهوية البصرية:** اللغة (عربي RTL، إنجليزي LTR، أم ثنائي اللغة)، الأرقام (`0-9` افتراضياً)، ألوان الهوية (HEX)، وهل يوجد شعار (Logo)؟
8. **الوحدات والمؤشرات:** ما الوحدات المطلوبة (اليومية والأستاذ العام وميزان المراجعة، القوائم المالية، أعمار الديون AR/AP، التسوية البنكية، الضريبة، المخزون، POS، الرواتب ومكافأة نهاية الخدمة، إدخال البيانات والرقابة QA، النمذجة المالية) وأهم 4–6 مؤشرات KPI؟
9. **الأمان وسجل التدقيق:** هل تحتاج إخفاء صفحات حسب الصلاحية (`xlSheetVeryHidden`)، حماية خلايا المعادلات، منع التكرار، وسجل تعديلات ونسخ احتياطي؟
10. **المخرجات والطباعة:** الملفات المطلوبة (`.xlsx`/`.xlsm`، وحدات `.bas`، حزمة طباعة `.pdf`، ملفات CSV بترميز UTF-8) ومقاس الورق (`A4` أم `Letter`)؟
```

---

## 3. Eight Curated Sector Presets (Fast-Track Reference)

| # | Sector Preset | Core Modules Pre-Selected | Key KPIs (Top 4–6) | Default Palette Preset |
| :-: | :--- | :--- | :--- | :--- |
| **1** | **Retail / POS** | `Home`, `POS_Entry`, `Inventory`, `Barcode`, `CashClose`, `Dashboard`, `GL` | Daily Sales, Gross Margin %, Avg Ticket, Low Stock SKUs, Cash Variance | Executive Excel Green (`#185C37`) |
| **2** | **Trading / Wholesale** | `Home`, `SalesOrders`, `Purchases`, `Inventory` (FIFO/WAC), `AR_AP_Aging`, `VAT`, `GL`, `Dashboard` | Revenue MTD, AR > 60d, Inventory Turnover, GP%, Cash Balance | Corporate Navy Consulting (`#0284C7`) |
| **3** | **Contracting / Projects** | `Home`, `BOQ_Costing`, `IPC_Billing`, `Retention`, `Subcontractors`, `CashFlow`, `GL`, `Dashboard` | Contract Value, % Complete, WIP / Unbilled, Retention Held, Project Margin | Warm Architecture (`#9A5B32`) |
| **4** | **Manufacturing** | `Home`, `BOM_Recipe`, `RawMaterials`, `WIP_Production`, `COGM_COGS`, `QC_Scrap`, `GL`, `Dashboard` | Unit Cost, Yield %, Scrap Rate, Raw Stock Days, Machine Downtime | Steel Slate (`#334155` + `#0284C7`) |
| **5** | **Clinic / Medical** | `Home`, `Patients_Entry` (Text ID), `Appointments`, `Insurance_Claims`, `Billing_VAT`, `DoctorPayout`, `Dashboard` | Daily Visits, Claim Approval %, AR Insurance > 60d, Revenue/Doctor, No-Show % | Light Minimal Teal (`#0F766E`) |
| **6** | **Restaurant / F&B** | `Home`, `POS_Shift`, `Recipe_FoodCost`, `Stock_Expiry`, `Suppliers`, `Labor_Tips`, `P&L`, `Dashboard` | Food Cost %, Prime Cost %, Covers/Day, Avg Check, Waste % | Warm Financial Print (`#B45309`) |
| **7** | **SaaS / Services** | `Home`, `CRM_Pipeline`, `Invoices_AR`, `DeferredRev`, `Timesheets`, `FinancialModel`, `GL`, `Dashboard` | MRR/ARR, Net Revenue Retention, Churn %, CAC/LTV, Runway (mo) | Royal Indigo (`#4F46E5`) |
| **8** | **Accounting Firm / CPA** | `Home`, `Client_Index`, `COA_Map`, `Journal_GL`, `TrialBalance`, `FinStatements`, `VAT_EInv`, `BankRec`, `AuditQA` | Unbalanced Clients (`0` target), Open Rec Items, VAT Deadlines, Close Progress % | Corporate Navy (`#1E293B` + `#185C37`) |

---

## 4. Complete 28-Skill Routing Matrix (1 Orchestrator + 27 Specialists)

| Domain | Skill Folder Name | Trigger Keywords / Scope | Primary Output |
| :--- | :--- | :--- | :--- |
| **Hub** | `excel-studio-orchestrator` | New builds, company discovery hard gate, multi-domain Swarm routing | Locked Company Brief + Skill Route |
| **D1** | `excel-company-interface-app-shell` | Company UI, app shell, splash/login, dark/light sidebar, kiosk mode | Branded `.xlsx`/`.xlsm` shell |
| **D1** | `excel-color-theory-and-palettes` | 60-30-10 palettes, 10 sector HEX sets, WCAG AA, Okabe-Ito, `theme1.xml`, print-safe inks | Cohesive theme + contrast guard |
| **D1** | `excel-typography-fonts-and-cell-styling` | LTR/RTL/CJK fonts, type scale, `###`-free widths, borders, Cell Styles, 4-sec number formats | Crisp typographic grid |
| **D1** | `excel-ribbon-buttons-and-shortcuts` | Shortcuts, QAT, Ribbon paths, `customUI14.xml`, Win/Mac KeyTips | Click paths, XML, cheat atlas |
| **D1** | `excel-spreadsheet-design-and-themes` | 3-tier tokens, `Data`/`Calc`/`UI`/`Archive`, `Ctrl+T` hygiene, Paste Special | Structured `###`-free workbook |
| **D1** | `excel-printing-pdf-and-page-setup` | Print Area, `Fit All Columns`, `Print Titles`, `A4`/`Letter`, PDF batch | Print setup + crisp PDF export |
| **D1** | `excel-forms-data-entry-and-validation` | Input forms, cascading dropdowns, `Combo Box`, `HYPERLINK`, HR/Arabic, barcodes | Protected input-only form |
| **D2** | `excel-macro-recorder-and-no-code-automation` | Record macro, `PERSONAL.XLSB`, Paste Values button, Unblock MOTW | No-code macro + `.xlsm` guard |
| **D2** | `excel-vba-core-and-error-handling` | `Option Explicit`, `Variant` arrays, `Dictionary`, error log, events | Fast ASCII `.bas` modules |
| **D2** | `excel-vba-userforms-and-crud-apps` | UserForm login, `MultiPage`, CRUD, live search, flat micro-interactions | Desktop CRUD UserForm app |
| **D2** | `excel-office-scripts-and-power-automate` | `Automate` tab TypeScript, SharePoint/email flows, Web Excel | `.osts` + Power Automate flow |
| **D2** | `excel-alerts-notifications-and-reminders` | No-VBA `🔔 (N)` Bell center, expiry/overdue queue, `Toast`, Outlook COM & webhooks | Unified Alert Center + digests |
| **D3** | `excel-formulas-dynamic-arrays-and-lambda` | `XLOOKUP`, `FILTER`/`UNIQUE`, `LET`/`LAMBDA`, `GROUPBY`/`PIVOTBY` | Locale-safe dynamic formulas |
| **D3** | `excel-data-cleaning-and-tables` | Dirty CSVs, `CHAR(160)`, Arabic norm, `Text to Columns`, `Ctrl+T` | Normalized Excel Table |
| **D3** | `excel-power-query-etl-and-m-code` | `From Folder`, `Unpivot`, `Merge`/`Append`, M functions, `>1M` rows | One-click `Refresh All` ETL |
| **D3** | `excel-statistics-and-megastat-addin` | `MegaStat.xlam`, `ToolPak`, *t*-test, ANOVA, regression, `Solver` | Verified stats + `p-value` text |
| **D4** | `excel-pivot-tables-data-model-and-dax` | PivotTables, Star Schema, Power Pivot DAX, camouflaged Slicers | Connected Pivot/DAX model |
| **D4** | `excel-charts-visuals-and-mckinsey-graphics` | Radial bar, Waterfall, Bullet, Gantt, Heatmap, Sparklines, KPI Hero | Okabe-Ito consulting charts |
| **D4** | `excel-interactive-dashboards-and-micro-ux` | Tab switchers, active pills, Camera Tool, delta arrows, PPT links | Interactive executive dashboard |
| **D5** | `excel-corporate-accounting-and-gl` | Full COA (`1xxx–5xxx`), Journal `Dr=Cr`, GL, TB, P&L/BS/CF, VAT, AR/AP, Bank Rec, Fixed Assets, EOSB | Audit-ready accounting suite |
| **D5** | `excel-data-entry-operations-and-qa` | High-speed clerk workflow, append-only staging, dupe/anomaly queue, quarantine log, audit trail, SLA KPIs | Error-proof ops & QA pipeline |
| **D5** | `excel-accounting-inventory-pos-and-hr-apps` | Lightweight POS, Inventory/FIFO/WAC/expiry, Payroll/Attendance, CMMS | Operational business templates |
| **D5** | `excel-erp-odoo-zoho-migration-and-bridge` | Odoo, Zoho Books/Inventory, SAP, Onyx, ERPNext, QuickBooks CSV import | Validated UTF-8 ERP import pack |
| **D5** | `excel-financial-modeling-and-valuation` | DCF, WACC, LBO, 3-statement model, debt sweep, sensitivity, SaaS ARR, Comps | Balanced model + valuation |
| **D5** | `excel-google-sheets-and-apps-script` | `QUERY`, `IMPORTRANGE`, `ARRAYFORMULA`, Apps Script, AppSheet, n8n | Cloud sheet + `.gs` triggers |
| **D5** | `excel-ai-copilot-python-and-openpyxl` | Copilot/Agent Mode, `=PY()`, `openpyxl`/`xlsxwriter`/`xlwings` | Automated workbook / AI prompt |
| **D5** | `excel-audit-and-mcp-workbook-control` | Forensic audit, buried hardcodes, `defusedxml`/recalc, Excel MCP, `OfficeCLI` | Audit report / MCP wiring |

---

## 5. Multi-Skill Playbooks & Locked Brief Template

| Workflow | Skill Chain |
| :--- | :--- |
| **Full Company Accounting & Ops Suite** | `company-interface-app-shell` -> `spreadsheet-design-and-themes` -> `corporate-accounting-and-gl` -> `data-entry-operations-and-qa` -> `interactive-dashboards-and-micro-ux` -> `printing-pdf-and-page-setup` |
| **High-Volume Data Entry + QA Desk** | `forms-data-entry-and-validation` -> `data-entry-operations-and-qa` -> `data-cleaning-and-tables` -> `audit-and-mcp-workbook-control` |
| **Desktop VBA Company App (UserForms)** | `company-interface-app-shell` -> `vba-core-and-error-handling` -> `vba-userforms-and-crud-apps` -> `accounting-inventory-pos-and-hr-apps` -> `printing-pdf-and-page-setup` |
| **Institutional Financial Model** | `spreadsheet-design-and-themes` -> `financial-modeling-and-valuation` -> `audit-and-mcp-workbook-control` -> `printing-pdf-and-page-setup` |
| **Automated Monthly BI Report** | `power-query-etl-and-m-code` -> `data-cleaning-and-tables` -> `pivot-tables-data-model-and-dax` -> `charts-visuals-and-mckinsey-graphics` -> `interactive-dashboards-and-micro-ux` |
| **ERP / Odoo / Zoho Migration** | `data-cleaning-and-tables` -> `data-entry-operations-and-qa` -> `erp-odoo-zoho-migration-and-bridge` |

### Locked Pre-Build Confirmation Brief Template
```markdown
### Confirmed Company Excel Technical Brief (v1.3)
- **Company / Sector / Scale:** [name · sector preset · branches · rows/mo]
- **Country / Currency / Tax / Weekend:** [country · currency · VAT/e-inv · FY start · weekend]
- **Accounting Basis & COA:** [IFRS/GAAP/SOCPA · Accrual/Cash · COA source · EOSB/Deprec]
- **Language / Script / Locale:** [lang · LTR/RTL/CJK · `,`/`;` · numerals · `A4`/`Letter`]
- **Platform & Runtime Mode:** [`.xlsx` No-VBA / `.xlsm` VBA / Office Scripts / Sheets / Python]
- **Palette & Fonts:** Preset `[name]` · Canvas `#___` · Card `#___` · Sidebar `#___` · Accent `#___` · Font `[name]`
- **Modules & Security:** [tab map · RBAC roles · `xlSheetVeryHidden` y/n · audit trail · backup]
- **Verification & Deliverables:** [files · `Dr=Cr` check · 0 formula errors · COM PDF/PNG · UI restore]
- **Routed Skills:** [ordered `excel-*` sequence]
```
> **Downstream Handoff:** *"Company Excel Brief locked above. Skip duplicate discovery questions already answered here; ask only if a strictly missing technical parameter blocks execution, and enforce your Hard Engineering & Multilingual Guards."*
