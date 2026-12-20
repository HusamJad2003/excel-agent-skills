# التحليل الشامل لمكتبة فيديوهات يوتيوب الخاصة ببرنامج Microsoft Excel

> تم جلب وتدقيق وتحليل **11,048 فيديو إكسل فريد ونشط** عبر **YouTube Data API v3** الرسمي (باستخدام `672` وحدة فقط من أصل `10,000` وحدة يومية مجانية — ودون الحاجة لتشغيل NotebookLM).

> [!IMPORTANT]
> **نطاق التحليل بشفافية:** يعتمد هذا التقرير على **البيانات الوصفية الرسمية الكاملة** عبر YouTube Data API v3 لكل فيديو (العنوان، الوصف، الوسوم Tags، الفصول/الطوابع الزمنية Chapters، المدة، المشاهدات، الإعجابات، التعليقات، توفر الترجمة النصية Captions، وتاريخ النشر). لا يسمح YouTube Data API v3 بتحميل النصوص الصوتية (`captions.download`) لقنوات الآخرين (يعيد `403`). وإذا أردت لاحقاً تحليلاً حرفياً لمنطوق أفضل 20–50 كورس فقط، يمكن تمريرها عبر **Gemini API** أو عبر دفتر **NotebookLM PRO** الجاهز لديك.

## 1. الملخص التنفيذي والأرقام الكلية

| المؤشر | القيمة |
| :--- | ---: |
| إجمالي فيديوهات الإكسل الصافية (بعد حذف التكرار و`3,066` Short و`188` فيديو غير مطابق) | **11,048 فيديو** |
| فيديوهات إنجليزية (`en`) | **8,407** (76.1%) |
| فيديوهات عربية (`ar`) | **2,641** (23.9%) |
| إجمالي ساعات الشرح | **2,754.8 ساعة** (~115 يوماً متواصلاً) |
| إجمالي المشاهدات | **1,010,058,181** (1.01B) |
| إجمالي الإعجابات | **14,674,949** (14.7M) |
| فيديوهات تتضمن ترجمة نصية (`Captions`) | **2,486** (22.5%) |
| فيديوهات مقسّمة إلى 3 فصول زمنية فأكثر (`Chapters`) | **3,496** (31.6%) |
| فيديوهاتك الأصلية من مساحة العمل المضمّنة | **103** أساسي + **10** تكميلي |

## 2. توزيع الفيديوهات حسب المدة

| فئة المدة | عدد الفيديوهات | النسبة |
| :--- | ---: | ---: |
| < 5 دقائق (سريع) | 3,139 | 28.4% |
| 5–15 دقيقة (مركّز) | 5,055 | 45.8% |
| 15–30 دقيقة (تطبيقي) | 1,745 | 15.8% |
| 30–60 دقيقة (مفصّل) | 641 | 5.8% |
| 60+ دقيقة (كورس كامل) | 468 | 4.2% |

## 3. خريطة المحاور الـ 12 ومحتوى الإكسل

| المحور | الإجمالي | عربي | إنجليزي | الساعات | المشاهدات | نسبة الترجمة |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| المعادلات والدوال (Formulas & Functions) | **3,837** | 895 | 2,942 | 715.2 | 320.6M | 17% |
| الاختصارات والطباعة والتنسيق (Shortcuts & Printing) | **1,800** | 412 | 1,388 | 326.1 | 167.6M | 25% |
| الماكرو وVBA وOffice Scripts | **1,309** | 118 | 1,191 | 585.0 | 105.6M | 33% |
| تنظيف البيانات والجداول (Data Cleaning & Tables) | **778** | 233 | 545 | 139.9 | 91.2M | 19% |
| المالية والمحاسبة والأعمال (Finance & Business) | **732** | 395 | 337 | 265.9 | 60.6M | 23% |
| باور كويري وتحويل البيانات (Power Query & ETL) | **550** | 117 | 433 | 148.6 | 43.5M | 24% |
| الرسوم البيانية والتصوير البصري (Charts & Visuals) | **532** | 61 | 471 | 116.1 | 54.2M | 20% |
| الجداول المحورية ونموذج البيانات (Pivot & Data Model) | **423** | 82 | 341 | 132.1 | 49.4M | 24% |
| الإحصاء والتحليل (Statistics & MegaStat) | **294** | 50 | 244 | 76.7 | 13.8M | 32% |
| الذكاء الاصطناعي وCopilot وPython في إكسل | **245** | 29 | 216 | 76.6 | 23.0M | 45% |
| كورسات ومشاريع كاملة (Full Courses) | **231** | 194 | 37 | 83.9 | 37.7M | 10% |
| لوحات التحكم ومؤشرات الأداء (Dashboards & KPIs) | **167** | 16 | 151 | 72.1 | 38.3M | 17% |
| مواضيع عامة ونصائح إكسل | **150** | 39 | 111 | 16.5 | 4.7M | 23% |

```mermaid
xychart-beta
    title "Distribution of Excel Videos by Topic Pillar"
    x-axis ["Formulas", "Shortcuts/Print", "VBA/Macros", "Cleaning/Tables", "Finance/Biz", "PowerQuery", "Charts", "Pivot/Model", "Stats", "AI/Python"]
    y-axis "Videos"
    bar [3837, 1800, 1309, 778, 732, 550, 532, 423, 294, 245]
```

## 4. أكثر الدوال والميزات ذكراً وتغطية (بعد تنظيف الكلمات الإنجليزية العامة)

| # | الدالة / الأداة | الإجمالي | فيديوهات عربية | فيديوهات إنجليزية |
| ---: | :--- | ---: | ---: | ---: |
| 1 | `VBA` | **1,795** | 226 | 1,569 |
| 2 | `Power Query` | **1,013** | 152 | 861 |
| 3 | `VLOOKUP` | **557** | 131 | 426 |
| 4 | `Conditional Formatting` | **388** | 54 | 334 |
| 5 | `Pivot Table` | **352** | 55 | 297 |
| 6 | `INDEX` | **304** | 31 | 273 |
| 7 | `DAX` | **285** | 37 | 248 |
| 8 | `MATCH` | **251** | 25 | 226 |
| 9 | `XLOOKUP` | **242** | 39 | 203 |
| 10 | `SUMIFS` | **232** | 53 | 179 |
| 11 | `Data Validation` | **230** | 27 | 203 |
| 12 | `FILTER` | **197** | 27 | 170 |
| 13 | `Power Pivot` | **174** | 24 | 150 |
| 14 | `COUNTIF` | **172** | 42 | 130 |
| 15 | `COUNTIFS` | **169** | 17 | 152 |
| 16 | `SUMPRODUCT` | **169** | 15 | 154 |
| 17 | `IF` | **126** | 12 | 114 |
| 18 | `Copilot` | **116** | 7 | 109 |
| 19 | `SUMIF` | **112** | 36 | 76 |
| 20 | `Slicer` | **108** | 28 | 80 |
| 21 | `LOOKUP` | **102** | 8 | 94 |
| 22 | `Flash Fill` | **88** | 16 | 72 |
| 23 | `Dynamic Arrays` | **80** | 6 | 74 |
| 24 | `AGGREGATE` | **77** | 1 | 76 |
| 25 | `LAMBDA` | **72** | 6 | 66 |
| 26 | `INDIRECT` | **69** | 13 | 56 |
| 27 | `TEXTJOIN` | **67** | 9 | 58 |
| 28 | `SEQUENCE` | **64** | 9 | 55 |
| 29 | `UNIQUE` | **63** | 8 | 55 |
| 30 | `GROUPBY` | **63** | 14 | 49 |

## 5. ترتيب أفضل قنوات الإكسل (عربي وإنجليزي)

### أ) أبرز القنوات العربية

| القناة | فيديوهات إكسل | الساعات | إجمالي المشاهدات | متوسط المشاهدات | مؤشر الجودة |
| :--- | ---: | ---: | ---: | ---: | ---: |
| المجلة الثقافية | **525** | 51.5 | 32.6M | 62.1K | 71.9 |
| عصام الصياد | **466** | 90.9 | 8.7M | 18.7K | 69.4 |
| Excel With Me   ممدوح صلاح الدين | **329** | 65.8 | 4.4M | 13.2K | 69.0 |
| AAA Excel’s Power | **268** | 95.8 | 1.9M | 7.1K | 66.2 |
| Excel Online - اكسل أونلاين | **210** | 43.1 | 6.5M | 30.9K | 71.5 |
| KAFS TOP | **175** | 11.5 | 3.4M | 19.7K | 64.3 |
| Mohamed Al Assaal - اتعلم مع العسال | **165** | 35.0 | 34.0M | 205.9K | 79.9 |
| ALMUNTHIR SAFFAN (‫المنذر سفان‬‎) | **132** | 26.7 | 15.9M | 120.4K | 77.1 |
| مدرسة تحليل البيانات | **131** | 30.7 | 328.0K | 2.5K | 61.9 |
| Mahmoud Osman — MR Excel | **93** | 27.5 | 547.9K | 5.9K | 66.8 |
| اتعلم Ahmed Sobhy | **60** | 4.3 | 132.2K | 2.2K | 55.1 |
| Mahmoud Mosleh | **41** | 3.2 | 948.0K | 23.1K | 52.9 |
| Mazen Analytics | **35** | 18.8 | 329.0K | 9.4K | 67.7 |
| محاسبة وضرائب وبس!!! | **23** | 1.8 | 318.9K | 13.9K | 51.4 |
| MAHMOUD FAJJAL | **15** | 2.3 | 987.3K | 65.8K | 65.6 |

### ب) أبرز القنوات الإنجليزية

| القناة | فيديوهات إكسل | الساعات | إجمالي المشاهدات | متوسط المشاهدات | نسبة الترجمة | مؤشر الجودة |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| excelisfun | **2,335** | 544.3 | 96.5M | 41.3K | 22% | 62.6 |
| TeachExcel | **701** | 105.9 | 52.9M | 75.5K | 3% | 65.9 |
| Excel For Freelancers | **654** | 663.0 | 48.7M | 74.5K | 96% | 78.1 |
| Chester Tugwell | **615** | 59.6 | 36.6M | 59.5K | 0% | 71.7 |
| Tiger Spreadsheet Solutions | **525** | 213.7 | 9.4M | 18.0K | 0% | 60.3 |
| TrumpExcel | **499** | 90.9 | 55.3M | 110.8K | 41% | 72.8 |
| Chandoo | **442** | 135.3 | 51.6M | 116.6K | 0% | 73.2 |
| Excel Campus - Jon | **419** | 57.4 | 71.8M | 171.4K | 3% | 73.3 |
| Leila Gharani | **403** | 70.5 | 204.7M | 508.0K | 60% | 88.2 |
| MyOnlineTrainingHub | **402** | 75.3 | 66.9M | 166.5K | 40% | 83.6 |
| MyExcelOnline.com | **269** | 31.1 | 3.1M | 11.4K | 94% | 66.8 |
| Kenji Explains | **230** | 51.1 | 66.4M | 288.8K | 26% | 86.1 |
| Excel Tutorials by EasyClick Academy | **214** | 12.3 | 58.6M | 273.9K | 99% | 79.9 |
| Goodly | **185** | 41.0 | 4.8M | 25.8K | 0% | 76.7 |
| Simple Sheets | **161** | 16.5 | 2.6M | 16.1K | 22% | 61.3 |

## 6. التطور الزمني لمحتوى الإكسل (2008 → 2026)

| السنة | الإجمالي | عربي | إنجليزي | المشاهدات |
| :--- | ---: | ---: | ---: | ---: |
| 2008 | 58 | 0 | 58 | 9.3M |
| 2009 | 156 | 0 | 156 | 22.5M |
| 2010 | 51 | 0 | 51 | 6.7M |
| 2011 | 354 | 0 | 354 | 17.5M |
| 2012 | 210 | 0 | 210 | 15.0M |
| 2013 | 345 | 41 | 304 | 20.1M |
| 2014 | 320 | 1 | 319 | 19.7M |
| 2015 | 327 | 0 | 327 | 36.6M |
| 2016 | 264 | 2 | 262 | 19.5M |
| 2017 | 403 | 56 | 347 | 70.5M |
| 2018 | 537 | 166 | 371 | 67.8M |
| 2019 | 783 | 162 | 621 | 117.0M |
| 2020 | 1,092 | 330 | 762 | 130.1M |
| 2021 | 1,216 | 464 | 752 | 156.4M |
| 2022 | 893 | 245 | 648 | 89.7M |
| 2023 | 885 | 202 | 683 | 81.3M |
| 2024 | 1,036 | 282 | 754 | 64.5M |
| 2025 | 1,144 | 341 | 803 | 42.3M |
| 2026 | 974 | 349 | 625 | 23.7M |

## 7. أهم الاستنتاجات التحليلية من 11,000+ فيديو

1. **المعادلات والدوال هي العمود الفقري:** تشكّل **34.7%** من كل الفيديوهات (3,837 فيديو)، وتتصدرها الدوال الكلاسيكية (`VLOOKUP`, `SUMIFS`, `COUNTIFS`, `SUMPRODUCT`) مع صعود واضح لدوال المصفوفات الديناميكية (`XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `LAMBDA`, `LET`).
2. **فجوة عربية ضخمة في الذكاء الاصطناعي وVBA ولوحات التحكم:** في محور `AI / Copilot / Python` يوجد **216 فيديو إنجليزي مقابل 29 عربياً فقط**، وفي `VBA / Macros / Office Scripts` **1191 إنجليزي مقابل 118 عربياً**، وفي `Dashboards` **151 إنجليزي مقابل 16 عربياً**.
3. **نقطة قوة عربية واضحة في المحاسبة والتطبيقات العملية والكورسات:** يتفوق المحتوى العربي عددياً في **المالية والمحاسبة والأعمال** (`395` عربياً مقابل `337` إنجليزياً) وفي **الكورسات والمشاريع الكاملة** (`194` عربياً)، بقيادة قنوات مثل المجلة الثقافية، عصام الصياد، ممدوح صلاح الدين، اتعلم مع العسال، المنذر سفان، وأكسل أونلاين.
4. **ذروة الإنتاج وتجدد المحتوى:** بلغ إنتاج فيديوهات الإكسل ذروته في **2021** (`1216` فيديو) ثم استعاد زخمه في **2024–2025** (`1036` و`1144` فيديو) مع موجة `Copilot` و`Python in Excel` و`Power Query`.
5. **المدة المثالية للتعلّم:** أغلب المحتوى (`45.8%`) مدته **5–15 دقيقة** (تعلّم مركّز)، مع وجود **468 كورساً كاملاً يتجاوز الساعة**.
6. **أهم ميزة لترتيب أولوياتك:** تتوفر **`3,496` فيديو بفصول زمنية واضحة** و**`2,486` فيديو بترجمة نصية** — القنوات الإنجليزية مثل `Excel For Freelancers` (`95.7%`) و`EasyClick Academy` (`98.6%`) و`MyExcelOnline` (`94.0%`) و`Kevin Stratvert` (`91.5%`) تتصدر توفر الترجمة النصية.

## 8. أفضل الفيديوهات على الإطلاق (حسب مؤشر الجودة والمشاهدات والحداثة)

### أ) أعلى 15 فيديو عربي تقييماً

| # | العنوان | القناة | المحور | المدة (د) | المشاهدات | التاريخ |
| ---: | :--- | :--- | :--- | ---: | ---: | :--- |
| 1 | [احترف اكسيل في اقل من 20 دقيقة - فيديو للمبتدئين و المحترفين تعليم اكسيل](https://www.youtube.com/watch?v=NUZLubPUm54) | اسلام بدر | Full Courses & Projects | 19.9 | 9.1M | 2019-12-19 |
| 2 | [اتعلم اكسل من الصفر للمبتدئين- الحلقه 1 - EXCEL from scratch](https://www.youtube.com/watch?v=uRs8_EJqTFo) | Mohamed Al Assaal - اتعلم مع العسال | Full Courses & Projects | 15.0 | 6.1M | 2021-02-13 |
| 3 | [كيفية عمل جدول على excel  - انشاء جدول على excel مع التنسيق - جداول الاكسل - تنسيق الجداول في الاكسل](https://www.youtube.com/watch?v=Rm7W9Hvn1I8) | KAFS TOP | Data Cleaning & Tables | 10.0 | 1.9M | 2022-07-11 |
| 4 | [كيفية عمل نموذج احترافي لإدخال وترحيل البيانات في الإكسيل بدون كتابة أكواد — Data Entry Form](https://www.youtube.com/watch?v=1U5NdPD9Kac) | المجلة الثقافية | VBA, Macros & Office Scripts | 16.5 | 255.4K | 2025-09-02 |
| 5 | [حلقه 2   تحويل البيانات بأستخدام Power Query   كورس تحليل البيانات بالاكسل](https://www.youtube.com/watch?v=cPWC-WNchJk) | Mohamed Al Assaal - اتعلم مع العسال | Statistics & Analysis | 37.5 | 358.4K | 2023-04-08 |
| 6 | [اتعلم اكسل من الصفر للمبتدئين - حلقه 2: ازاي تتعامل مع التاريخ في ال اكسل و تستخدم معادلات اساسيه](https://www.youtube.com/watch?v=XcuXLqLNJCY) | Mohamed Al Assaal - اتعلم مع العسال | Full Courses & Projects | 9.7 | 2.4M | 2021-02-16 |
| 7 | [شرح برنامج الاكسل على الموبايل —— ستصبح محترف اكسيل على الجوال 🔥](https://www.youtube.com/watch?v=ubBcx6Lyc_I) | نبذة ابداعية | Shortcuts, Printing & Tips | 27.3 | 122.4K | 2024-05-12 |
| 8 | [إحترف الاكسل في 10 دقائق بالذكاء الاصطناعي!](https://www.youtube.com/watch?v=RtiedFIVbBQ) | Smart Tech Arabic | AI, Copilot & Python in Excel | 8.4 | 249.3K | 2024-11-15 |
| 9 | [معادلات في الإكسيل يجب أن تعرفها— أهم معادلات الإكسيل وأكثرها استخداماً وشيوعاً.](https://www.youtube.com/watch?v=pG-t3baR5AQ) | المجلة الثقافية | Formulas & Functions | 22.9 | 768.7K | 2022-02-22 |
| 10 | [الاكسل — 15 اختصار لتصبح محترف فى برنامج الاكسل](https://www.youtube.com/watch?v=dsgBYppw5Gs) | Nology - نولوجي | Shortcuts, Printing & Tips | 3.5 | 1.9M | 2017-03-16 |
| 11 | [Excel Sumifs - حلقه 3 : اتعلم اكسل من الصفر معادلة](https://www.youtube.com/watch?v=-fQ0dblhHUM) | Mohamed Al Assaal - اتعلم مع العسال | Formulas & Functions | 3.9 | 1.8M | 2021-02-20 |
| 12 | [Excel for Beginners حلقه 4 : اتعلم اكسل من الصفر للمبتدئين - عمليات حسابيه اساسيه](https://www.youtube.com/watch?v=KoE-9Ux0AXw) | Mohamed Al Assaal - اتعلم مع العسال | Full Courses & Projects | 8.6 | 1.3M | 2021-02-23 |
| 13 | [شرح برنامج اكسل excel من الهاتف كامل للمبتدئين](https://www.youtube.com/watch?v=wKnoD1hVmtA) | كيف؟ | Shortcuts, Printing & Tips | 10.0 | 313.8K | 2024-05-19 |
| 14 | [الجداول الديناميكيه في الاكسل هتغير حياتك](https://www.youtube.com/watch?v=xZ1-Hvo68Ak) | Mohamed Al Assaal - اتعلم مع العسال | Formulas & Functions | 16.1 | 1.1M | 2021-09-04 |
| 15 | [Excel for Beginners - Filters حلقه 5 : اتعلم اكسل من الصفر للمبتدئين - استخدم التنقية](https://www.youtube.com/watch?v=tVa-KQhcSWA) | Mohamed Al Assaal - اتعلم مع العسال | Full Courses & Projects | 8.3 | 1.1M | 2021-02-27 |

### ب) أعلى 15 فيديو إنجليزي تقييماً

| # | العنوان | القناة | المحور | المدة (د) | المشاهدات | التاريخ |
| ---: | :--- | :--- | :--- | ---: | ---: | :--- |
| 1 | [Power Query for Beginners: Automate Your Excel Work in 25 Mins](https://www.youtube.com/watch?v=x7mzOYEn0XA) | Leila Gharani | Power Query & ETL | 27.0 | 977.3K | 2025-07-24 |
| 2 | [How to use Microsoft Power Query](https://www.youtube.com/watch?v=0aeZX1l4JT4) | Kevin Stratvert | Power Query & ETL | 16.6 | 3.5M | 2020-11-24 |
| 3 | [Stop Writing Huge Excel Formulas. (Use ONE DOT Instead)](https://www.youtube.com/watch?v=5h4wRTbmsSw) | Leila Gharani | Formulas & Functions | 10.4 | 1.2M | 2025-03-27 |
| 4 | [VLOOKUP in Excel — Step-by-Step Tutorial for Beginners](https://www.youtube.com/watch?v=xIynD1gFOLo) | Kevin Stratvert | Formulas & Functions | 5.7 | 3.6M | 2024-10-02 |
| 5 | [Pivot Table Excel — Step-by-Step Tutorial](https://www.youtube.com/watch?v=dvbLrwD2SpA) | Kevin Stratvert | Pivot Tables & Data Model | 8.6 | 2.3M | 2024-10-07 |
| 6 | [The Excel Timeline chart you'll actually keep using (free template included)](https://www.youtube.com/watch?v=GP1W4fKWUrA) | Leila Gharani | Charts & Visualization | 10.9 | 846.1K | 2025-11-25 |
| 7 | [Excel Charts and Graphs Tutorial](https://www.youtube.com/watch?v=eHtZrIb0oWY) | Kevin Stratvert | Charts & Visualization | 24.5 | 1.6M | 2023-08-02 |
| 8 | [How To Create A Powerful Point Of Sale (POS) Application In Excel [Full Training & Free Download]](https://www.youtube.com/watch?v=C-jw10s8esw) | Excel For Freelancers | VBA, Macros & Office Scripts | 100.0 | 9.3M | 2020-02-25 |
| 9 | [Bring ChatGPT INSIDE Excel to Solve ANY Problem Lightning FAST](https://www.youtube.com/watch?v=kQPUWryXwag) | Leila Gharani | AI, Copilot & Python in Excel | 11.8 | 3.0M | 2023-02-06 |
| 10 | [The End of Tutorials? This Free AI Changes How You Learn Software Forever — Google AI Studio](https://www.youtube.com/watch?v=3cvczHJSRNs) | Kevin Stratvert | AI, Copilot & Python in Excel | 10.3 | 554.7K | 2025-01-10 |
| 11 | [Stop Sending Ugly Pivot Tables to Your Boss](https://www.youtube.com/watch?v=7eqGp_K4hIE) | Leila Gharani | Data Cleaning & Tables | 16.3 | 1.0M | 2026-04-16 |
| 12 | [Python in Excel Tutorial for Beginners (=PY, pandas, Charts)](https://www.youtube.com/watch?v=FbBXtqtRnWU) | Leila Gharani | AI, Copilot & Python in Excel | 19.0 | 2.0M | 2023-08-22 |
| 13 | [I saw my boss do these 10 things in Excel!](https://www.youtube.com/watch?v=HgfC3etOgsU) | Chandoo | Shortcuts, Printing & Tips | 7.6 | 2.7M | 2022-10-04 |
| 14 | [Excel Tutorial for Beginners — How to Use Excel](https://www.youtube.com/watch?v=0tdlR1rBwkM) | Leila Gharani | Shortcuts, Printing & Tips | 15.9 | 3.3M | 2021-02-04 |
| 15 | [Microsoft Copilot Tutorial](https://www.youtube.com/watch?v=d-CuF6dlqLg) | Kevin Stratvert | AI, Copilot & Python in Excel | 14.2 | 2.0M | 2024-07-29 |

## 9. أفضل الكورسات الكاملة (45+ دقيقة) — مسار التعلّم من الصفر للاحتراف

### أ) كورسات عربية كاملة

| # | العنوان | القناة | المدة (د) | المشاهدات | التاريخ |
| ---: | :--- | :--- | ---: | ---: | :--- |
| 1 | [Excel for Data Analysis Bootcamp — من الصفر للاحتراف في مكان واحد](https://www.youtube.com/watch?v=YL5sFhP4NL4) | Mazen Analytics | 380.8 | 175.9K | 2026-07-18 |
| 2 | [كيفية عمل Dashboard تفاعليه فى الاكسل](https://www.youtube.com/watch?v=bC0CpqsniOQ) | Excel Online - اكسل أونلاين | 49.2 | 319.5K | 2021-01-03 |
| 3 | [اتعلم الاكسيل من الصفر للإحتراف — Master Excel from Zero to Hero](https://www.youtube.com/watch?v=QvVpcxcd99k) | Mahmoud Osman — MR Excel | 279.5 | 65.0K | 2026-10-28 |
| 4 | [تصميم برنامج كامل اضافة و ترحيل بيانات العاملين من شيت لاخر وطباعة التقرير النهائى فى الاكسل](https://www.youtube.com/watch?v=1Ags4L4ir3A) | Excel With Me   ممدوح صلاح الدين | 52.6 | 248.0K | 2021-08-06 |
| 5 | [كورس باوركويري كامل — من البداية خطوة بخطوة (Power Query)](https://www.youtube.com/watch?v=OHXwnPiECB0) | AAA Excel’s Power | 287.3 | 116.7K | 2020-08-22 |
| 6 | [مشروع إكسيل كامل لتحليل البيانات من الالف للياء (تحليل طلبات كافيه) فى اقل من ساعة (بالعربي)](https://www.youtube.com/watch?v=t930FH9aVLs) | مدرسة تحليل البيانات | 45.6 | 23.8K | 2025-08-27 |
| 7 | [ازاي تعمل Dashboard احترافية تفاعلية في Excel خطوة بخطوة — Interactive Excel Dashboard](https://www.youtube.com/watch?v=15JNR1CZ6yQ) | Mahmoud Osman — MR Excel | 77.1 | 40.5K | 2026-09-13 |
| 8 | [ازاي تعمل داشبورد احترافية في الاكسيل خلال دقائق — Build a Professional Excel Dashboard](https://www.youtube.com/watch?v=r4MJ-Gnrqqs) | Mahmoud Osman — MR Excel | 51.7 | 17.6K | 2026-10-19 |
| 9 | [تصميم برنامج المشتريات والمبيعات وادارة المخزون بالكامل من البداية للنهاية فى الاكسل](https://www.youtube.com/watch?v=GCXbn7fkDwU) | Excel With Me   ممدوح صلاح الدين | 46.2 | 108.8K | 2021-10-04 |
| 10 | [Create Excel Tracker — بناء نظام متابعة شخصي على Excel للحياة والفلوس والشغل](https://www.youtube.com/watch?v=L-Rk-8z27WI) | Mahmoud Osman — MR Excel | 47.8 | 14.2K | 2026-06-01 |

### ب) كورسات إنجليزية كاملة

| # | العنوان | القناة | المدة (د) | المشاهدات | التاريخ |
| ---: | :--- | :--- | ---: | ---: | :--- |
| 1 | [How To Create A Powerful Point Of Sale (POS) Application In Excel [Full Training & Free Download]](https://www.youtube.com/watch?v=C-jw10s8esw) | Excel For Freelancers | 100.0 | 9.3M | 2020-02-25 |
| 2 | [Full Project in Excel with Interactive Dashboard — Excel Project — Excel Project from Start to End](https://www.youtube.com/watch?v=XeWfLNe3moM) | Data Tutorials | 103.3 | 1.0M | 2023-03-17 |
| 3 | [How To Create A Complete Inventory Management System In Excel From Scratch + FREE DOWNLOAD](https://www.youtube.com/watch?v=Mh9cHoXaBug) | Excel For Freelancers | 153.5 | 1.9M | 2023-05-30 |
| 4 | [Beginner to Pro FREE Excel Data Analysis Course](https://www.youtube.com/watch?v=v2oNWja7M2E) | Chandoo | 49.3 | 2.5M | 2021-08-12 |
| 5 | [Master Excel Pivot Tables, Excel Slicers and Interactive Excel Dashboards -  FULL COURSE!](https://www.youtube.com/watch?v=vA2NiYiGkgs) | MyExcelOnline.com | 638.0 | 937.7K | 2020-03-13 |
| 6 | [Interactive Excel Dashboards & ONE CLICK Update!](https://www.youtube.com/watch?v=K74_FNnlIF8) | MyOnlineTrainingHub | 52.4 | 10.5M | 2017-12-19 |
| 7 | [Use Power Query Better Than 99% Of People](https://www.youtube.com/watch?v=v3ZPfEkbNJQ) | Goodly | 47.7 | 263.2K | 2026-08-26 |
| 8 | [Complete Excel Tutorial for Data Analysis in 4 Hours (with FREE Files)](https://www.youtube.com/watch?v=7QNgqq154gE) | Chandoo | 236.7 | 1.6M | 2024-12-26 |
| 9 | [Learn Power Pivot & DAX for Power BI with 20 Beginner to PRO Examples (Sample file included)](https://www.youtube.com/watch?v=PQ5lALdFHCU) | Chandoo | 53.9 | 543.0K | 2022-06-14 |
| 10 | [Excel Maintenance Tracker: Work Orders, Scheduler & Dashboard In One App [Free Download]](https://www.youtube.com/watch?v=5hNvxqVNJOY) | Excel For Freelancers | 139.2 | 541.2K | 2022-02-22 |

## 10. أفضل 3 فيديوهات مرشّحة لكل محور (عربي + إنجليزي)

### المعادلات والدوال (Formulas & Functions)
- **عربي:**
  - [معادلات في الإكسيل يجب أن تعرفها— أهم معادلات الإكسيل وأكثرها استخداماً وشيوعاً.](https://www.youtube.com/watch?v=pG-t3baR5AQ) — *المجلة الثقافية* (22.9 د، 768.7K مشاهدة)
  - [Excel Sumifs - حلقه 3 : اتعلم اكسل من الصفر معادلة](https://www.youtube.com/watch?v=-fQ0dblhHUM) — *Mohamed Al Assaal - اتعلم مع العسال* (3.9 د، 1.8M مشاهدة)
  - [الجداول الديناميكيه في الاكسل هتغير حياتك](https://www.youtube.com/watch?v=xZ1-Hvo68Ak) — *Mohamed Al Assaal - اتعلم مع العسال* (16.1 د، 1.1M مشاهدة)
- **إنجليزي:**
  - [Stop Writing Huge Excel Formulas. (Use ONE DOT Instead)](https://www.youtube.com/watch?v=5h4wRTbmsSw) — *Leila Gharani* (10.4 د، 1.2M مشاهدة)
  - [VLOOKUP in Excel — Step-by-Step Tutorial for Beginners](https://www.youtube.com/watch?v=xIynD1gFOLo) — *Kevin Stratvert* (5.7 د، 3.6M مشاهدة)
  - [You Don't Need VLOOKUP & XLOOKUP, You Need This — Excel](https://www.youtube.com/watch?v=82YzPaQ-6TI) — *MyOnlineTrainingHub* (7.4 د، 1.7M مشاهدة)

### الاختصارات والطباعة والتنسيق (Shortcuts & Printing)
- **عربي:**
  - [شرح برنامج الاكسل على الموبايل —— ستصبح محترف اكسيل على الجوال 🔥](https://www.youtube.com/watch?v=ubBcx6Lyc_I) — *نبذة ابداعية* (27.3 د، 122.4K مشاهدة)
  - [الاكسل — 15 اختصار لتصبح محترف فى برنامج الاكسل](https://www.youtube.com/watch?v=dsgBYppw5Gs) — *Nology - نولوجي* (3.5 د، 1.9M مشاهدة)
  - [شرح برنامج اكسل excel من الهاتف كامل للمبتدئين](https://www.youtube.com/watch?v=wKnoD1hVmtA) — *كيف؟* (10.0 د، 313.8K مشاهدة)
- **إنجليزي:**
  - [I saw my boss do these 10 things in Excel!](https://www.youtube.com/watch?v=HgfC3etOgsU) — *Chandoo* (7.6 د، 2.7M مشاهدة)
  - [Excel Tutorial for Beginners — How to Use Excel](https://www.youtube.com/watch?v=0tdlR1rBwkM) — *Leila Gharani* (15.9 د، 3.3M مشاهدة)
  - [Excel Tutorial : Print Setup in Excel — Microsoft Excel #exceltutorial](https://www.youtube.com/watch?v=NxiICg9yfWg) — *Computer Gyan* (16.3 د، 882.3K مشاهدة)

### الماكرو وVBA وOffice Scripts
- **عربي:**
  - [كيفية عمل نموذج احترافي لإدخال وترحيل البيانات في الإكسيل بدون كتابة أكواد — Data Entry Form](https://www.youtube.com/watch?v=1U5NdPD9Kac) — *المجلة الثقافية* (16.5 د، 255.4K مشاهدة)
  - [صنع واجهة دخول اسم مستخدم وكلمة مرور على الإكسل Excel Username and Password Form](https://www.youtube.com/watch?v=GoEFqD3NLfc) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (19.9 د، 134.5K مشاهدة)
  - [تصميم برنامج كامل اضافة و ترحيل بيانات العاملين من شيت لاخر وطباعة التقرير النهائى فى الاكسل](https://www.youtube.com/watch?v=1Ags4L4ir3A) — *Excel With Me   ممدوح صلاح الدين* (52.6 د، 248.0K مشاهدة)
- **إنجليزي:**
  - [How To Create A Powerful Point Of Sale (POS) Application In Excel [Full Training & Free Download]](https://www.youtube.com/watch?v=C-jw10s8esw) — *Excel For Freelancers* (100.0 د، 9.3M مشاهدة)
  - [Power Automate Desktop Tutorial: Web Scraping Made Easy (Free, No Code)](https://www.youtube.com/watch?v=DgBZiBIgh3w) — *Leila Gharani* (13.2 د، 1.5M مشاهدة)
  - [How to Create & Use Excel Macros (Real world example)](https://www.youtube.com/watch?v=An-2Nxf_Dms) — *Leila Gharani* (10.2 د، 2.0M مشاهدة)

### تنظيف البيانات والجداول (Data Cleaning & Tables)
- **عربي:**
  - [كيفية عمل جدول على excel  - انشاء جدول على excel مع التنسيق - جداول الاكسل - تنسيق الجداول في الاكسل](https://www.youtube.com/watch?v=Rm7W9Hvn1I8) — *KAFS TOP* (10.0 د، 1.9M مشاهدة)
  - [طريقة تحديد البيانات المكررة بالإكسيل— حذف البيانات المكررة—منع تكرار البيانات— أسرار الإكسل](https://www.youtube.com/watch?v=HhqDmRPqs-0) — *المجلة الثقافية* (3.9 د، 982.6K مشاهدة)
  - [10 Excel NEW Updates 10 تحديثات جديدة للإكسل](https://www.youtube.com/watch?v=d0EJ_Neb5X0) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (14.9 د، 26.9K مشاهدة)
- **إنجليزي:**
  - [Stop Sending Ugly Pivot Tables to Your Boss](https://www.youtube.com/watch?v=7eqGp_K4hIE) — *Leila Gharani* (16.3 د، 1.0M مشاهدة)
  - [Master Data Analysis on Excel in Just 10 Minutes](https://www.youtube.com/watch?v=_g5roKHj95o) — *Kenji Explains* (11.5 د، 3.5M مشاهدة)
  - [Master Data Cleaning Essentials on Excel in Just 10 Minutes](https://www.youtube.com/watch?v=jxq4-KSB_OA) — *Kenji Explains* (10.3 د، 1.6M مشاهدة)

### المالية والمحاسبة والأعمال (Finance & Business)
- **عربي:**
  - [خدعة إنقسام الخلية — من أهم خدع الإكسيل](https://www.youtube.com/watch?v=A3Uyj17BPGY) — *عصام الصياد* (11.2 د، 1.1M مشاهدة)
  - [حساب مجموع ومعدل درجات الطلاب والنتيجة وترتيب الطالب — اكسل Excel للمبتدئين](https://www.youtube.com/watch?v=0QervmiFjiY) — *Excel With Me   ممدوح صلاح الدين* (9.7 د، 200.5K مشاهدة)
  - [خدعة CTRL & J — من أهم خدع الإكسيل](https://www.youtube.com/watch?v=5YHisAHWZcc) — *عصام الصياد* (5.5 د، 394.5K مشاهدة)
- **إنجليزي:**
  - [Excel for Accounting - 10 Excel Functions You NEED to KNOW!](https://www.youtube.com/watch?v=m_SH0TOLsIc) — *Leila Gharani* (19.1 د، 2.4M مشاهدة)
  - [Excel Personal Finance Tracker 101 — Build & Automate Yours in Minutes](https://www.youtube.com/watch?v=ZdqNZizZ6N0) — *MyOnlineTrainingHub* (16.9 د، 1.0M مشاهدة)
  - [Day in the Life of a Goldman Sachs Investment Banking Intern NYC](https://www.youtube.com/watch?v=-jxVa0QenlE) — *Kenji Explains* (11.3 د، 2.1M مشاهدة)

### باور كويري وتحويل البيانات (Power Query & ETL)
- **عربي:**
  - [تجميع الملفات في الإكسل بطريقة البور كويري Combine Data using Power Query](https://www.youtube.com/watch?v=jxU5u9oQpvg) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (14.2 د، 173.6K مشاهدة)
  - [كورس باوركويري كامل — من البداية خطوة بخطوة (Power Query)](https://www.youtube.com/watch?v=OHXwnPiECB0) — *AAA Excel’s Power* (287.3 د، 116.7K مشاهدة)
  - [ابدأ Power Query من الصفر — Power Query Course Introduction](https://www.youtube.com/watch?v=Spn4Lv836lY) — *Mahmoud Osman — MR Excel* (18.6 د، 12.7K مشاهدة)
- **إنجليزي:**
  - [Power Query for Beginners: Automate Your Excel Work in 25 Mins](https://www.youtube.com/watch?v=x7mzOYEn0XA) — *Leila Gharani* (27.0 د، 977.3K مشاهدة)
  - [How to use Microsoft Power Query](https://www.youtube.com/watch?v=0aeZX1l4JT4) — *Kevin Stratvert* (16.6 د، 3.5M مشاهدة)
  - [Power Query - Beginner to PRO Masterclass in 30 minutes](https://www.youtube.com/watch?v=MMdcczmULrU) — *Chandoo* (35.3 د، 639.6K مشاهدة)

### الرسوم البيانية والتصوير البصري (Charts & Visuals)
- **عربي:**
  - [طريقه عمل رسم بياني إحترافي بسهوله في الاكسيل 😎](https://www.youtube.com/watch?v=S6Cb1k7nU6U) — *Mohamed Qonswa* (14.3 د، 160.1K مشاهدة)
  - [تلوين الخلية حسب النص الموجود بداخلها أوتوماتيكياً وإضافة شريط التقدم.](https://www.youtube.com/watch?v=ZipUHwRgG_E) — *المجلة الثقافية* (2.9 د، 302.6K مشاهدة)
  - [متابعة المهام اليوميه باستخدام — Check List — بشكل إحترافى فى الإكسل](https://www.youtube.com/watch?v=5Cjy49ArRmI) — *Excel Online - اكسل أونلاين* (14.8 د، 82.6K مشاهدة)
- **إنجليزي:**
  - [The Excel Timeline chart you'll actually keep using (free template included)](https://www.youtube.com/watch?v=GP1W4fKWUrA) — *Leila Gharani* (10.9 د، 846.1K مشاهدة)
  - [Excel Charts and Graphs Tutorial](https://www.youtube.com/watch?v=eHtZrIb0oWY) — *Kevin Stratvert* (24.5 د، 1.6M مشاهدة)
  - [Make Beautiful Excel Charts Like The Economist (file included)](https://www.youtube.com/watch?v=wP8NWRR0Fdg) — *Leila Gharani* (19.1 د، 662.7K مشاهدة)

### الجداول المحورية ونموذج البيانات (Pivot & Data Model)
- **عربي:**
  - [احترف ال Pivot Tables في الاكسل - الجزء 1  - Excel : حلقه ١٢](https://www.youtube.com/watch?v=IM666zAXFtc) — *Mohamed Al Assaal - اتعلم مع العسال* (19.3 د، 818.3K مشاهدة)
  - [الشرح الكامل Power Pivot Complete Guide في الإكسل](https://www.youtube.com/watch?v=LucNsFVqnpw) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (29.7 د، 115.3K مشاهدة)
  - [7 مهارات احترافيه متعرفهمش في ال Pivot Tables في الاكسل](https://www.youtube.com/watch?v=lK_qJAhZpms) — *Mohamed Al Assaal - اتعلم مع العسال* (12.7 د، 241.8K مشاهدة)
- **إنجليزي:**
  - [Pivot Table Excel — Step-by-Step Tutorial](https://www.youtube.com/watch?v=dvbLrwD2SpA) — *Kevin Stratvert* (8.6 د، 2.3M مشاهدة)
  - [Excel Pivot Table EXPLAINED in 10 Minutes (Productivity tips included!)](https://www.youtube.com/watch?v=UsdedFoTA68) — *Leila Gharani* (13.4 د، 4.5M مشاهدة)
  - [Create a Pivot Table from Multiple Sheets in Excel — Comprehensive Tutorial!](https://www.youtube.com/watch?v=Yv7QBZXEDDc) — *Leila Gharani* (11.0 د، 2.0M مشاهدة)

### الإحصاء والتحليل (Statistics & MegaStat)
- **عربي:**
  - [حلقه 2   تحويل البيانات بأستخدام Power Query   كورس تحليل البيانات بالاكسل](https://www.youtube.com/watch?v=cPWC-WNchJk) — *Mohamed Al Assaal - اتعلم مع العسال* (37.5 د، 358.4K مشاهدة)
  - [Analyze Data in Excel ميزة تحليل البيانات في الإكسل](https://www.youtube.com/watch?v=FykyVLqcE0k) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (10.8 د، 77.2K مشاهدة)
  - [احترف تحليل البيانات في الإكسيل في 15 دقيقة — Master Data Analysis on Excel in Just 15 Minutes](https://www.youtube.com/watch?v=phuvoxc3vm8) — *المجلة الثقافية* (15.7 د، 25.7K مشاهدة)
- **إنجليزي:**
  - [Forecasting in Excel with Seasonality (Forecast Sheet)](https://www.youtube.com/watch?v=j22tLUQQDh4) — *Leila Gharani* (5.7 د، 996.7K مشاهدة)
  - [How to Make a Histogram in Excel](https://www.youtube.com/watch?v=yh5ihdHwmTk) — *Excel Tutorials by EasyClick Academy* (4.6 د، 1.1M مشاهدة)
  - [Excel Financial Modeling — Sensitivity & Scenario Analysis](https://www.youtube.com/watch?v=oBs4GoubFcY) — *Kenji Explains* (14.3 د، 643.9K مشاهدة)

### الذكاء الاصطناعي وCopilot وPython في إكسل
- **عربي:**
  - [إحترف الاكسل في 10 دقائق بالذكاء الاصطناعي!](https://www.youtube.com/watch?v=RtiedFIVbBQ) — *Smart Tech Arabic* (8.4 د، 249.3K مشاهدة)
  - [تجربة Copilot ضمن الأوفيس - هل يستحق التجربة؟](https://www.youtube.com/watch?v=0NBc5B0kvk8) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (13.0 د، 74.2K مشاهدة)
  - [Claude in Excel كلود في الإكسل](https://www.youtube.com/watch?v=dCPoGDVOp2M) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (14.2 د، 48.5K مشاهدة)
- **إنجليزي:**
  - [Bring ChatGPT INSIDE Excel to Solve ANY Problem Lightning FAST](https://www.youtube.com/watch?v=kQPUWryXwag) — *Leila Gharani* (11.8 د، 3.0M مشاهدة)
  - [The End of Tutorials? This Free AI Changes How You Learn Software Forever — Google AI Studio](https://www.youtube.com/watch?v=3cvczHJSRNs) — *Kevin Stratvert* (10.3 د، 554.7K مشاهدة)
  - [Python in Excel Tutorial for Beginners (=PY, pandas, Charts)](https://www.youtube.com/watch?v=FbBXtqtRnWU) — *Leila Gharani* (19.0 د، 2.0M مشاهدة)

### كورسات ومشاريع كاملة (Full Courses)
- **عربي:**
  - [احترف اكسيل في اقل من 20 دقيقة - فيديو للمبتدئين و المحترفين تعليم اكسيل](https://www.youtube.com/watch?v=NUZLubPUm54) — *اسلام بدر* (19.9 د، 9.1M مشاهدة)
  - [اتعلم اكسل من الصفر للمبتدئين- الحلقه 1 - EXCEL from scratch](https://www.youtube.com/watch?v=uRs8_EJqTFo) — *Mohamed Al Assaal - اتعلم مع العسال* (15.0 د، 6.1M مشاهدة)
  - [اتعلم اكسل من الصفر للمبتدئين - حلقه 2: ازاي تتعامل مع التاريخ في ال اكسل و تستخدم معادلات اساسيه](https://www.youtube.com/watch?v=XcuXLqLNJCY) — *Mohamed Al Assaal - اتعلم مع العسال* (9.7 د، 2.4M مشاهدة)
- **إنجليزي:**
  - [Beginner to Pro FREE Excel Data Analysis Course](https://www.youtube.com/watch?v=v2oNWja7M2E) — *Chandoo* (49.3 د، 2.5M مشاهدة)
  - [How to Start Making Money with Excel (For All Skill Levels)](https://www.youtube.com/watch?v=1fECYW0EWrg) — *MyOnlineTrainingHub* (6.2 د، 352.8K مشاهدة)
  - [How to use Microsoft Planner — Complete Guide — Add to Teams](https://www.youtube.com/watch?v=nn0S9KPbN84) — *Leila Gharani* (16.9 د، 1.2M مشاهدة)

### لوحات التحكم ومؤشرات الأداء (Dashboards & KPIs)
- **عربي:**
  - [كيفية عمل Dashboard تفاعليه فى الاكسل](https://www.youtube.com/watch?v=bC0CpqsniOQ) — *Excel Online - اكسل أونلاين* (49.2 د، 319.5K مشاهدة)
  - [اعمل لوحة تحكم احترافيه في الاكسل في نص ساعه - حلقه 14 من اتعلم الاكسل - Excel Dashboard](https://www.youtube.com/watch?v=PsGdCePVsPw) — *Mohamed Al Assaal - اتعلم مع العسال* (32.4 د، 675.9K مشاهدة)
  - [تصميم داشبورد احترافي باستخدام Excel وClaude](https://www.youtube.com/watch?v=O1BBvRIKwcE) — *ALMUNTHIR SAFFAN (‫المنذر سفان‬‎)* (1.1 د، 76.6K مشاهدة)
- **إنجليزي:**
  - [Full Project in Excel with Interactive Dashboard — Excel Project — Excel Project from Start to End](https://www.youtube.com/watch?v=XeWfLNe3moM) — *Data Tutorials* (103.3 د، 1.0M مشاهدة)
  - [Secrets to Building Excel Dashboards in Under 15 Minutes & UPDATES with 1 CLICK!](https://www.youtube.com/watch?v=9p6tWCHbtPQ) — *MyOnlineTrainingHub* (13.3 د، 1.8M مشاهدة)
  - [Make an Awesome Excel Dashboard in Just 15 Minutes](https://www.youtube.com/watch?v=jeYjtEX3RAE) — *Kenji Explains* (15.4 د، 1.9M مشاهدة)

## 11. الملفات الجاهزة الناتجة

- **ملف الروابط الصافية فقط (بدون أي تنسيق — `11,048` سطراً):** `./excel_all_youtube_urls_plain.txt`
- **الكتالوج التحليلي الكامل (CSV متوافق مع Excel العربي):** `./excel_youtube_master_catalog.csv`
- **ملاحظة NotebookLM:** روابط ملف `.txt` مرتّبة تنازلياً حسب **مؤشر الجودة** — لذا أول **300 سطر** تمثّل أفضل 300 فيديو إكسل على الإطلاق في كامل المكتبة (مناسبة تماماً لسقف حسابك `NotebookLM PRO`!).
