# Text Cleaning, Arabic Unicode Normalization, Date/Number Rescue & Error Auditing

Precision formulas and checklists for stripping invisible characters, normalizing Arabic text safely (search key vs display value!), rescuing stubborn text-stored dates and numbers, and auditing spreadsheet integrity before delivery.

---

## 1. Stripping Spaces, Non-Breaking Spaces (`CHAR(160)`) & Hidden Characters

Standard `TRIM()` only removes ASCII spaces (`CHAR(32)`). Web, ERP, PDF, and WhatsApp copies inject **non-breaking spaces (`CHAR(160)`)**, **line breaks (`CHAR(10)`/`CHAR(13)`)**, and **zero-width characters (`UNICHAR(8203)` / `8204` / `8205` / `65279` BOM)**.

### 1.1 Universal Clean Formula (Drop-In Helper Column)
```excel
=TRIM(CLEAN(
    SUBSTITUTE(
        SUBSTITUTE(
            SUBSTITUTE(
                SUBSTITUTE(A2, CHAR(160), " "),
            CHAR(10), " "),
        CHAR(13), " "),
    UNICHAR(8203), "")
))
```
- **When to also strip BOM (`UNICHAR(65279)`) or Right-to-Left/Left-to-Right Marks (`8206`/`8207`):**
  ```excel
  =SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(B2, UNICHAR(65279), ""), UNICHAR(8206), ""), UNICHAR(8207), "")
  ```
- **Detect Hidden Chars Fast:** Compare `=LEN(A2)` vs `=LEN(TRIM(CLEAN(SUBSTITUTE(A2,CHAR(160)," "))))`. If `LEN` differs, `XLOOKUP`/`COUNTIF` joins will silently fail!
- **Inspect Exact First/Last Codepoint:** `=UNICODE(LEFT(A2, 1))` and `=UNICODE(RIGHT(A2, 1))`.

### 1.2 Case & Whitespace Standardization
- English names: `=PROPER(TRIM(A2))` *(audit acronyms like `LLC`, `KSA`, `VAT`, `ERP` afterwards!)*
- SKU/Codes: `=UPPER(SUBSTITUTE(TRIM(A2), " ", ""))`
- Emails: `=LOWER(TRIM(A2))`
- Phone digits only (Excel 365): `=REGEXREPLACE(A2, "[^\d+]", "")`

---

## 2. Arabic Unicode Normalization (Preserve Display, Normalize Search Key!)

> **Golden Rule:** Keep the original Arabic spelling untouched in the `Display Name` column for invoices/contracts/UI. Put the normalized string in a hidden or helper **`SearchKey_AR`** column used strictly for `XLOOKUP`, `MATCH`, deduplication, and `COUNTIFS`!

### 2.1 Complete Arabic Normalization Map (Pure `UNICHAR` — Encoding-Proof!)
| Transformation | Raw Characters | Normalized Target | `UNICHAR` Codepoints |
| :--- | :--- | :--- | :--- |
| **Alef variants** | `أ` `إ` `آ` `ٱ` | `ا` (bare Alef) | `1571`, `1573`, `1570`, `1649` → `1575` |
| **Alef Maqsura → Ya** | `ى` | `ي` | `1609` → `1610` |
| **Ta Marbuta → Ha** *(optional key only!)* | `ة` | `ه` | `1577` → `1607` |
| **Tatweel / Kashida** | `ـ` | `""` (remove) | `1600` → `""` |
| **Tashkeel / Diacritics** | `ً ٌ ٍ َ ُ ِ ّ ْ` | `""` (remove) | `1611`–`1618` → `""` |
| **Arabic-Indic digits → Western** | `٠١٢٣٤٥٦٧٨٩` | `0123456789` | `1632`–`1641` → `48`–`57` |
| **Eastern Persian/Urdu digits** | `۰۱۲۳۴۵۶۷۸۹` | `0123456789` | `1776`–`1785` → `48`–`57` |
| **Arabic Comma / Semicolon** | `،` `؛` | `,` `;` | `1548` → `,`, `1563` → `;` |

### 2.2 Formula — Full Arabic Key Normalizer (Works in Excel 2016–365!)
```excel
=LET(
    s0, TRIM(CLEAN(SUBSTITUTE(A2, CHAR(160), " "))),
    s1, SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(s0, UNICHAR(1571), UNICHAR(1575)), UNICHAR(1573), UNICHAR(1575)), UNICHAR(1570), UNICHAR(1575)), UNICHAR(1649), UNICHAR(1575)),
    s2, SUBSTITUTE(SUBSTITUTE(s1, UNICHAR(1600), ""), UNICHAR(1609), UNICHAR(1610)),
    s3, SUBSTITUTE(s2, UNICHAR(1577), UNICHAR(1607)),
    s3
)
```
### 2.3 Strip All Tashkeel / Diacritics (Excel 365 `REDUCE` or `REGEXREPLACE`)
```excel
=REGEXREPLACE(A2, "[\x{064B}-\x{065F}\x{0670}\x{0640}]", "")
```
*(Or legacy-safe `REDUCE`:)*
```excel
=REDUCE(A2, SEQUENCE(8,1,1611), LAMBDA(t, cp, SUBSTITUTE(t, UNICHAR(cp), "")))
```
### 2.4 Convert Arabic-Indic Digits (`٠١٢٣٤٥٦٧٨٩`) to Western ASCII (`0123456789`)
```excel
=REDUCE(A2, SEQUENCE(10,1,0), LAMBDA(t, d, SUBSTITUTE(t, UNICHAR(1632+d), TEXT(d,"0"))))
```
*(Then wrap with `NUMBERVALUE(...)` if the result should be a true numeric value!)*

### 2.5 Fixing `Text`-Encoded Arabic CSV Opens
Never double-click a UTF-8 Arabic CSV in Excel (displays mojibake like `Ø§Ù„Ø³Ù„Ø§Ù…`)! Always import via **`Data > Get Data > From File > From Text/CSV`** and explicitly set **File Origin: `65001: Unicode (UTF-8)`**.

---

## 3. Text-to-Number & Text-to-Date Rescue

### 3.1 Text-Stored Numbers (`SUM` Returns `0`, Green Corner Triangle)
Choose the fastest method for the dataset:
1. **In-Place Multiply by 1 (zero formulas!):** Type `1` in an empty cell -> `Ctrl+C` -> select messy number column -> **`Ctrl + Alt + V`** -> check **`Multiply`** -> `OK` -> delete the `1`.
2. **Formula Locale-Safe Rescue (`NUMBERVALUE`):**
   - EU string `"1.234,56"` → `=NUMBERVALUE(A2, ",", ".")` → **`1234.56`**
   - US string `"1,234.56"` → `=NUMBERVALUE(A2, ".", ",")` → **`1234.56`**
3. **Strip Currency Symbols & Spaces:**
   ```excel
   =VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM(A2), CHAR(160), ""), "SAR", ""), ",", ""))
   ```
4. **Trailing Minus Sign from SAP/ERP (`"1,250.00-"`):**
   ```excel
   =IF(RIGHT(TRIM(A2),1)="-", -VALUE(LEFT(TRIM(A2), LEN(TRIM(A2))-1)), VALUE(A2))
   ```

### 3.2 Text-Stored or Swapped-Locale Dates (`DD/MM/YYYY` vs `MM/DD/YYYY`)
**Best Zero-Formula Rescue (`Text to Columns`):**
1. Select the single date column (must be 1 column only!).
2. **`Data > Text to Columns`** -> **`Next`** -> **`Next`** (skip delimiter step!).
3. Step 3: Select **`Date`** -> pick the **SOURCE** format (e.g., **`DMY`** for UK/Arab/EU dates on a US-locale PC!) -> **`Finish`**. Excel converts them immediately into true serial dates matching your system display!

**Formula Rescue (ISO `"YYYY-MM-DD"` or `"DD/MM/YYYY"` strings):**
```excel
=DATE(VALUE(MID(A2,7,4)), VALUE(MID(A2,4,2)), VALUE(LEFT(A2,2)))
```
*(Verify true date with `=ISNUMBER(B2)` -> must return **`TRUE`**! Never rely on `TEXT()` strings for downstream date arithmetic.)*

---

## 4. Error & Data-Quality Auditing Checklist

Run before handing off **any** workbook:

1. **Locate Every Error Cell:** `Home > Find & Select > Go To Special... > Formulas` -> check **Errors** only -> `OK`.
2. **Find Hardcoded Overrides Inside Formula Columns:** Select calculated column -> **`Ctrl + \`** (Select Row Differences) or **`Go To Special > Constants`** inside formula blocks!
3. **Verify Numeric Integrity:**
   - Count non-numeric entries in supposedly numeric columns: `=SUMPRODUCT(--(NOT(ISNUMBER(tblSales[Amount]))))` (target: **`0`**).
   - Detect leading/trailing spaces: `=SUMPRODUCT(--(tblSales[SKU] <> TRIM(tblSales[SKU])))` (target: **`0`**).
   - Detect duplicate primary keys: `=SUMPRODUCT(--(COUNTIF(tblSales[ID], tblSales[ID]) > 1))` (target: **`0`**).
   - Detect blank mandatory cells: `=COUNTBLANK(tblSales[Date])` (target: **`0`**).
4. **Trace Suspicious Cells:** **`Formulas > Formula Auditing > Error Checking`**, **`Trace Precedents`**, **`Trace Dependents`**, and **`Evaluate Formula`**.
5. **Convert Formulas to Values Safely (When Archiving):** `Ctrl + C` -> **`Alt + H, V, V`** (Paste Values) **only on archival snapshots**, never on live `Dashboard`/`Calculation` tabs.
6. **Check Hidden Rows/Columns & Filters:** **`Data > Clear`** (confirm no leftover AutoFilter hides records during reconciliation!); unhide audit columns or document intentionally hidden calculation tabs.
