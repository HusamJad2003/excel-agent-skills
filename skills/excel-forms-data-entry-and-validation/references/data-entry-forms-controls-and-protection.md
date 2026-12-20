# Data Entry Forms, Form Controls, Staging Row & Sheet Protection

Complete operator-grade form design preserving 100% of prior `macro-recorder-forms-and-vba.md` and `activity-trackers-checklists-and-exports.md` craft — plus Microsoft 365 in-cell Checkboxes, locked input-only protection, and RTL form ergonomics.

**Sources:** *SUPER EASY Excel Data Entry Form (NO VBA)* (Leila Gharani — `2,213,070` views, https://www.youtube.com/watch?v=cNpFB8M1-dI); *How to Make an Automated Data Entry Form in Excel* (Kevin Stratvert — `765,030` views, https://www.youtube.com/watch?v=qABzZRI4mEY); *How To Create An Excel Data Entry Form WITHOUT A UserForm* (Excel For Freelancers — `1,537,305` views, https://www.youtube.com/watch?v=SnA3cct-2IM); *How to Lock Cells in Excel to Protect your Formulas & Only Allow Input where Needed* (Leila Gharani — `1,189,937` views, https://www.youtube.com/watch?v=8ibe27Zuf0A); *كيفية عمل نموذج احترافي لإدخال وترحيل البيانات في الإكسيل بدون كتابة أكواد* (المجلة الثقافية — NB1).

---

## 1. Option A — Excel's Built-In Instant Data Entry Form (Zero Setup!)

Best for quick operational data entry directly into a `Ctrl+T` Table (no custom layout needed):
1. Convert your dataset to an official Excel Table (**`Ctrl + T`**).
2. Add the hidden **`Form...`** button to your Quick Access Toolbar:
   - `File > Options > Quick Access Toolbar` → Choose commands from: **`Commands Not in the Ribbon`** → select **`Form...`** → **`Add`** → **`OK`**.
3. Click any cell inside your Table and click the QAT **`Form...`** icon.
4. Enter/Edit/Delete/Find Previous/Next records via `Tab` and `Enter` — Excel auto-appends to the Table and protects formula columns from accidental typing!

---

## 2. Option B — Branded Sheet Data Entry Form + Staging Mirror Row

### Visual Anatomy (LTR · Mirrors Automatically on RTL!)
- **Header Banner:** Dark navy `#0F172A` or Excel Green `#185C37`, bold white `16–18 pt` title + company logo.
- **2-Column Operator Card:** Label muted `#475569` on left, **Input cell** tinted `#EFF6FF` with subtle `#93C5FD` border (`11–12 pt`, generous `26–28 pt` row height) on right!
- **Required Field Indicator:** Red asterisk `*` in label + live **`Form Ready Check`** badge (`=IF(COUNTA(C6,C8,C10)=3,"READY TO SUBMIT","MISSING REQUIRED FIELDS")`).
- **Gridlines OFF** (`Alt + W, V, G`), **Formula Bar & Headings optional OFF** in final App Mode.

### Form Controls vs Modern In-Cell Checkboxes
*Enable `Developer` tab: Right-click Ribbon → `Customize the Ribbon` → check `Developer`.*

| Control | Path | Best Use | Caveat |
| :--- | :--- | :--- | :--- |
| **Modern Checkboxes** (M365!) | `Insert > Cell Controls > Checkbox` | Task completion, Paid/Approved, Active flags (value is native `TRUE`/`FALSE`!) | M365 only — shows `TRUE`/`FALSE` in older Excel |
| **Form Control Check Box** | `Developer > Insert > Form Controls > Check Box` | Compatible checklists (delete label text, link to cell, drag down!) | Always prefer **Form Controls** over ActiveX (Mac/crash risk!) |
| **Option Buttons (Radio)** | `Developer > Insert > Form Controls > Option Button` | Mutually exclusive choices (e.g., `Male`/`Female`, `Cash`/`Card`/`Transfer`) | Wrap each separate group inside a **Group Box** frame! |
| **Combo Box (Dropdown)** | `Developer > Insert > Form Controls > Combo Box` | Resettable/large dropdown lists (`=INDEX(list, linkedNum)`) | Returns row index number (`1,2,3...`), not text! |
| **Submit Button** | `Developer > Insert > Form Controls > Button` | Assign recorded transfer macro or `modCRUDAndSearch.bas` Save sub | Never assign to `.xlsx` — save as **`.xlsm`**! |

**Sources:** *Excel's NEW Checkboxes Are Incredibly Cool!* (Leila Gharani — `671,833` views, https://www.youtube.com/watch?v=DNl9DzNwjv8); *Combo Box in Excel: Dependent Drop-Down That Resets (No VBA)* (`173,607` views, https://www.youtube.com/watch?v=aSPtWo3IiOM); *Interactive Checklist Template with Checkboxes* (Chester Tugwell).

### 5-Step Staging Mirror Row Workflow (No-Code Transfer Macro)
1. On **`Form`** sheet, design labeled inputs, Dropdowns (`Data > Data Validation > List`), and Option Buttons.
2. On **`Database`** (`Transactions`) sheet, keep Row 1 headers matching every form field.
3. On a dedicated **`Staging`** helper row (e.g., Row `2` of `Staging`, or `=Form!D6` mirror row directly linked to every input), mirror each field live:
   - `=Form!D6` (Date)
   - `=IF(Form!Z1=1,"Cash",IF(Form!Z1=2,"Card","Transfer"))` (from Option Button linked cell `Z1`!)
   - `=IF(Form!D14="","",TRIM(Form!D14))`
4. Record Transfer Macro (`View > Macros > Record Macro` — details in `excel-macro-recorder-and-no-code-automation`):
   - Copy Staging mirror row → switch to `Database` → insert row / jump to first blank row → **Paste VALUES (`Ctrl + Shift + V`)** + format date!
   - Return to `Form`, clear **unlocked input cells only**, click **`Stop Recording`**.
   - **CRITICAL:** Never paste *formulas* into historical database rows — clearing the form would wipe every historical record!
5. Assign **`Submit`** Button, protect sheet, and save as **`.xlsm`**.

---

## 3. Protected Input-Only Sheet (`Tab` Flow Lock)

Stops operators from accidentally deleting formulas, headers, or logos!
1. Press **`Ctrl + A`** → **`Ctrl + 1`** → **`Protection`** tab → ensure **`Locked`** is **CHECKED** (Excel default).
2. Hold **`Ctrl`** and click **ONLY** the light-blue operator input cells (plus any Checkbox/Option Button linked cells — **forgetting linked cells throws an error when clicking controls!**).
3. Press **`Ctrl + 1 > Protection`** → **UNCHECK `Locked`** → `OK`.
4. Go to **`Review > Protect Sheet`**:
   - **UNCHECK** `Select locked cells` *(magic UX trick: pressing **`Tab`** jumps ONLY between input fields in clean keyboard order!)*
   - **CHECK** `Select unlocked cells` (and optionally `Format columns` if needed).
   - Enter password (store securely in admin doc — remind team sheet protection is accidental-edit guard, NOT strong encryption!).
5. **High-Speed Keyboard Flow:**
   - **`Tab` / `Shift + Tab`:** Next / previous input field.
   - **`Alt + Down Arrow`:** Open dropdown validation list without touching the mouse!
   - **`Ctrl + ;`** / **`Ctrl + Shift + :`:** Stamp today's date / current time instantly!

---

## 4. Arabic / RTL Data Entry Ergonomics

- Enable `Page Layout > Sheet Right-to-Left` (`rightToLeft = True`).
- Labels sit on the **RIGHT** (`Col C`, right-aligned, `readingOrder = 2`); Inputs sit on the **LEFT** (`Col D`).
- Override **`readingOrder = 1` (LTR)** + `horizontal = "left"` explicitly on: **SKU, Barcode, Email, Phone, IBAN, URL, Invoice Code**.
- Place primary **`حفظ / Submit`** button on the **LEFT** of the action bar and **`مسح / Clear`** on the **RIGHT**.
