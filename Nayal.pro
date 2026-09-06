NEYAL PRO — COMPLETE EXCEL VBA SALES SYSTEM

MASTER BUILD SPECIFICATION

You are an expert Excel VBA developer and software architect.

Build a fully functional real-world sales and accounting system named "NEYAL PRO" using Microsoft Excel with VBA.

This is NOT a mockup, NOT a visual prototype, and NOT a collection of empty worksheets.

The final deliverable must consist of TWO REAL, FUNCTIONAL, LINKED MACRO-ENABLED EXCEL WORKBOOKS (.XLSM) that can be copied to another Windows computer and used for daily business operations.

The system must work with Microsoft Excel 2007 or later as much as technically possible.

Do not replace VBA functionality with modern Excel-only functions that are unavailable in Excel 2007.

---

PART 1 — FILE STRUCTURE

Create exactly two main files:

FILE 1

NEYAL PRO - DAILY.xlsm

This is the operational daily sales workbook.

FILE 2

NEYAL PRO - REPORTS.xlsm

This is the management and reporting workbook.

The two workbooks must communicate with each other automatically.

Do NOT require the user to manually copy and paste sales data every day.

---

PART 2 — DAILY WORKBOOK

The daily workbook must contain these worksheets:

1. HOME
2. SALES DATA
3. CASH JOURNAL
4. INVENTORY / PRODUCTS
5. SETTINGS
6. DAILY SUMMARY
7. HIDDEN SYSTEM DATA

Arabic worksheet names are preferred if they do not cause technical problems.

The visible user interface must be Arabic and RTL.

The project name displayed throughout the application must be:

النيال PRO

---

PART 3 — MAIN DAILY INTERFACE

The first visible worksheet must be a professional dashboard.

It must contain large buttons:

- New Daily
- Open Input Form
- Cash Box
- Daily Summary
- Close Daily
- Reopen Daily
- Open Reports
- Settings
- Exit

Arabic labels:

- يومية جديدة
- إدخال عملية
- الصندوق
- ملخص اليومية
- إغلاق اليومية
- إعادة فتح اليومية
- التقارير
- الإعدادات
- خروج

Use a professional blue theme.

The interface must be clean, simple and suitable for daily use.

The user should NOT normally type directly into database cells.

---

PART 4 — REAL VBA USERFORM

Create a real VBA UserForm named:

frmSalesEntry

This must be an actual Excel VBA UserForm, not a worksheet imitation.

The form must be RTL / Arabic where possible.

Fields:

1. Operation Type
2. Code
3. Category
4. Weight
5. Currency
6. Amount
7. Exchange Rate
8. Description
9. Date
10. Time

Buttons:

- Save
- New
- Cancel
- Close

Arabic:

- حفظ
- جديد
- إلغاء
- إغلاق

---

PART 5 — OPERATION TYPES

The system supports exactly three operation types:

1. بيع
2. مرتجع
3. مصروف

Rules:

SALE

Adds to sales.

RETURN

Subtracts from sales.

EXPENSE

Does NOT count as product sales.

It must affect the cash box.

---

PART 6 — PRODUCT / CODE SYSTEM

Create a product master table.

Columns:

- Code
- Category
- Description
- Price per kilogram
- Active

There are exactly 7 categories initially.

The user must be able to modify the product master data from Settings / Products.

When the user selects a Code in the input form:

The Category must automatically be filled.

The Price per kilogram must automatically be retrieved.

The user must NOT have to type the category manually.

---

PART 7 — AUTOMATIC WEIGHT CALCULATION

Weight must be calculated automatically.

For Syrian Pound transactions:

Weight = Amount in SYP / Price per kilogram

The user should not normally type the weight manually.

If the operation is a return, the calculation must follow the return rules.

The system must prevent invalid calculations when price per kilogram is zero or missing.

Display an appropriate warning.

---

PART 8 — CURRENCY

The system supports:

- Syrian Pound (ل.س)
- US Dollar ($)

The user selects the currency in the input form.

If currency is SYP:

Store the amount in the SYP field.

If currency is USD:

Store the amount in the USD field.

Do NOT mix currencies.

---

PART 9 — MANDATORY EXCHANGE RATE

The exchange rate is mandatory.

Before saving any transaction:

If exchange rate is empty, zero, or invalid:

DO NOT save.

Show:

"سعر الصرف إجباري"

The exchange rate must be stored with the daily data.

It should be visible in the daily header.

---

PART 10 — MANDATORY DESCRIPTION

The Description / البيان field is mandatory.

If empty:

DO NOT save.

Show:

"البيان مطلوب"

---

PART 11 — VALIDATION

The system must validate:

- Operation type
- Code
- Amount
- Exchange rate
- Description
- Product price
- Daily status

Do not allow invalid transactions.

---

PART 12 — DAILY TRANSACTION TABLE

The underlying daily data table must contain:

1. Transaction Number
2. Date
3. Time
4. Operation
5. Code
6. Category
7. Weight
8. SYP Amount
9. USD Amount
10. Exchange Rate
11. Description
12. User / Seller if enabled

The first transaction number is 1.

Numbers increase automatically.

---

PART 13 — DAILY SUMMARY

Create a real daily summary.

Display:

SYP

- Total Sales
- Total Returns
- Total Expenses
- Net Sales
- Net Cash Movement

USD

- Total Sales
- Total Returns
- Total Expenses
- Net Sales
- Net Cash Movement

Also display:

- Total Weight
- Number of Sales
- Number of Returns
- Number of Expenses
- Number of Transactions

All values must be calculated automatically from the transaction database.

---

PART 14 — CASH BOX

Create a real Cash Box section.

The cash box must separately track:

Syrian Pound

- Sales
- Returns
- Expenses
- Net

USD

- Sales
- Returns
- Expenses
- Net

Do not mix SYP and USD.

---

PART 15 — CASH COUNTING

Create a cash-counting interface.

SYP denominations:

- 500
- 200
- 100
- 50
- 25
- 10

The user enters ONLY the quantity of each denomination.

The system calculates:

Quantity × denomination

and calculates the total cash automatically.

Do the same for USD denominations using a configurable denomination list.

The user should not manually calculate the total.

---

PART 16 — DAILY CLOSING

Create a real "Close Daily" function.

When the user clicks:

إغلاق اليومية

ask for the administrator password.

If correct:

1. Save all data.
2. Update daily status to CLOSED.
3. Prevent normal data entry.
4. Protect worksheets.
5. Disable editing of transactions.
6. Record closing date and time.
7. Transfer / synchronize the daily data to the Reports workbook.
8. Mark the daily file as closed.

After closing, the normal user must not be able to modify the daily transactions.

---

PART 17 — ADMIN PASSWORD

Create administrator authentication.

Initial administrator password:

NeyalPro@2026

The password must be stored securely within the VBA project as far as Excel VBA permits.

Administrator-only operations:

- Close Daily
- Reopen Daily
- Change Settings
- Edit Products
- Change Exchange Rate after transactions
- Modify system configuration
- Access hidden system sheets

Normal users must not have access to these functions.

---

PART 18 — REOPEN DAILY

Create:

إعادة فتح اليومية

This requires administrator password.

If correct:

- Unprotect workbook/sheets.
- Change status to OPEN.
- Allow transactions again.

Record the reopening date/time.

---

PART 19 — NEW DAILY

Create:

يومية جديدة

The system must create a new daily workbook based on the daily template.

File naming:

NEYAL PRO - DD-MM-YYYY.xlsm

Example:

NEYAL PRO - 07-09-2026.xlsm

Each day must have its own file.

The previous day's file must remain intact.

---

PART 20 — DAILY FILE ARCHIVE

Never overwrite an old daily file.

Each date must have its own daily workbook.

The system should use a dedicated folder:

NEYAL PRO\Daily

If the folder does not exist, create it.

---

PART 21 — REPORTS WORKBOOK

The second workbook:

NEYAL PRO - REPORTS.xlsm

must be the management system.

It must contain:

1. Dashboard
2. Daily Reports
3. Monthly Reports
4. Category Reports
5. Cash Reports
6. Inventory Reports
7. Budget
8. Daily Archive / Imported Data
9. Settings
10. Hidden System Data

---

PART 22 — REPORTS DASHBOARD

Create a professional management dashboard.

Display:

- Today's Sales
- Today's Returns
- Today's Expenses
- Today's Net
- Monthly Sales
- Monthly Returns
- Monthly Expenses
- Monthly Net
- Total Weight
- Cash SYP
- Cash USD

Use professional blue styling.

All values must update from the stored daily data.

---

PART 23 — MONTHLY REPORT

Create a monthly report.

The administrator selects:

- Month
- Year

The system calculates:

- Total Sales
- Total Returns
- Total Expenses
- Net Sales
- Total Weight
- Average price per kg
- Number of transactions
- Number of sales
- Number of returns
- Number of expenses

Separate SYP and USD reporting.

---

PART 24 — CATEGORY REPORT

There are seven categories.

For each category show:

- Total Weight
- Total Sales SYP
- Total Sales USD
- Returns
- Net
- Average price per kg
- Number of transactions

The report must update automatically.

---

PART 25 — INVENTORY

Create inventory tracking.

Track:

- Opening quantity / weight
- Incoming
- Sales
- Returns
- Closing quantity / weight

Inventory must be connected to product/category information.

---

PART 26 — BUDGET

Create a budget section.

Allow management to enter:

- Budget amount
- Expenses
- Remaining budget

Separate SYP and USD if appropriate.

Calculate remaining balance automatically.

---

PART 27 — LINK BETWEEN THE TWO FILES

The Daily workbook and Reports workbook must be linked.

When a daily file is closed:

The system must send its finalized data to:

NEYAL PRO - REPORTS.xlsm

The Reports workbook must store the imported data in a permanent database sheet.

The same daily file must not be imported twice.

Use:

- Date
- Daily file ID
- Transaction ID

to prevent duplicate imports.

---

PART 28 — OFFLINE OPERATION

The system must NOT require internet access.

It must operate completely offline.

All data is stored locally in Excel files.

---

PART 29 — BACKUP

Create an administrator backup function.

It should copy:

- Daily files
- Reports workbook

to a configurable backup folder.

Never delete the original data during backup.

---

PART 30 — SECURITY

Protect:

- Formula cells
- Database sheets
- System sheets
- Reports calculations
- VBA project as much as technically possible
- Daily closed files

Normal users should interact mainly through buttons and UserForms.

Do not expose internal formulas unnecessarily.

---

PART 31 — ERROR HANDLING

Every VBA procedure must contain proper error handling.

Never allow VBA errors such as:

"Run-time error 9"

to appear to the normal user.

Instead show an Arabic message explaining the problem.

Example:

"حدث خطأ أثناء حفظ العملية. يرجى المحاولة مرة أخرى."

---

PART 32 — EXCEL 2007 COMPATIBILITY

Use VBA and Excel functions compatible with Excel 2007 wherever possible.

Avoid:

- Dynamic arrays
- XLOOKUP
- FILTER
- LET
- modern Office-only APIs

Prefer:

- VLOOKUP
- INDEX/MATCH
- SUMIF
- SUMIFS
- COUNTIF
- COUNTIFS
- standard VBA

---

PART 33 — USER EXPERIENCE

The normal workflow must be extremely simple:

1. Open NEYAL PRO.
2. Open today's daily.
3. Enter exchange rate.
4. Click "إدخال عملية".
5. Select operation.
6. Select code.
7. Category appears automatically.
8. Enter amount.
9. Weight calculates automatically.
10. Enter description.
11. Click Save.
12. Continue entering transactions.
13. At end of day click Close Daily.
14. Administrator enters password.
15. Daily closes and data is transferred to Reports.

---

PART 34 — IMPORTANT DESIGN RULE

Do NOT make the user type directly into Excel database rows during normal operation.

The UserForm is the primary transaction-entry method.

The worksheets are for storage, calculations and reporting.

---

PART 35 — FILE QUALITY REQUIREMENT

The final files must be real working files.

Do NOT deliver:

- empty mockups
- screenshots
- fake buttons
- buttons that do nothing
- formulas without data structure
- VBA code that is not connected to the interface
- placeholder UserForms
- links that do not work

Every button must perform its intended function.

---

PART 36 — REQUIRED VBA COMPONENTS

Create and connect the required VBA modules, including at minimum:

- modMain
- modDaily
- modSales
- modCash
- modReports
- modSecurity
- modBackup
- modUtilities

Create:

- frmSalesEntry
- frmCashCount
- frmSettings
- frmAdminLogin

Add required Workbook and Worksheet event code.

---

PART 37 — BUTTON CONNECTIONS

Every visible button must have a working macro.

For example:

"إدخال عملية" → frmSalesEntry.Show

"إغلاق اليومية" → administrator authentication → close procedure

"إعادة فتح اليومية" → administrator authentication → reopen procedure

"يومية جديدة" → create daily workbook

"التقارير" → open reports workbook

"الصندوق" → open cash interface

---

PART 38 — PROTECTION RULE

Protection must not prevent VBA from operating.

Use:

UserInterfaceOnly:=True

where appropriate.

The administrator must be able to unlock protected sheets after authentication.

---

PART 39 — AUTOMATIC DATE AND TIME

Every saved transaction must automatically receive:

- Current date
- Current time

The user should not need to enter them manually.

---

PART 40 — DATA INTEGRITY

When saving a transaction:

Validate everything first.

Only after all validation passes should the transaction be written.

If saving fails, do not create a partial transaction.

---

PART 41 — DUPLICATE PROTECTION

Every transaction must have a unique transaction identifier.

Example:

DailyDate + TransactionNumber

Do not allow duplicate IDs.

---

PART 42 — REPORT REFRESH

The Reports workbook must provide:

تحديث التقارير

This refreshes all calculations and imported daily information.

If a daily workbook is already imported, do not duplicate it.

---

PART 43 — OPEN DAILY

The system must have:

فتح يومية اليوم

It should locate today's daily workbook.

If it exists:

Open it.

If it does not exist:

Ask whether to create a new daily.

---

PART 44 — SETTINGS

Administrator settings must include:

- Shop Name
- Exchange Rate
- Product Codes
- Categories
- Price per kg
- Backup Folder
- Daily Folder
- Reports File Location
- Administrator Password Change

All settings must be protected.

---

PART 45 — ARABIC UI

All user-facing text must be Arabic.

Use RTL alignment.

Examples:

النيال PRO

المبيعات

المرتجعات

المصروفات

الصندوق

سعر الصرف

البيان

الفئة

الرمز

الوزن

المبلغ

إغلاق اليومية

فتح يومية جديدة

التقارير

الإعدادات

حفظ

إلغاء

خروج

---

PART 46 — BLUE DESIGN

Use a professional blue theme.

Use:

- Dark blue headers
- Light blue input areas
- White background
- Clear borders
- Large readable buttons
- Consistent fonts
- Arabic RTL layout

Do not make the design overly complicated.

It must be suitable for fast daily data entry.

---

PART 47 — FINAL TESTING

Before delivering the files, test this complete scenario:

1. Create a new daily.
2. Enter exchange rate.
3. Add a sale.
4. Select a code.
5. Confirm category auto-fills.
6. Confirm price is retrieved.
7. Enter amount.
8. Confirm weight calculation.
9. Save.
10. Add a return.
11. Add an expense.
12. Check daily totals.
13. Check cash totals.
14. Perform cash counting.
15. Close the daily.
16. Confirm normal editing is blocked.
17. Confirm the administrator can reopen it.
18. Close it again.
19. Transfer it to Reports.
20. Open Reports.
21. Confirm the daily appears exactly once.
22. Check monthly totals.
23. Check category totals.
24. Check cash report.
25. Close and reopen both files.
26. Confirm the data remains intact.

---

PART 48 — DELIVERY REQUIREMENT

Deliver these final files:

NEYAL PRO - DAILY.xlsm

and

NEYAL PRO - REPORTS.xlsm

Both must be complete and functional.

Also provide a short:

README - NEYAL PRO.txt

explaining:

- How to install
- Where to put the two files
- How to start
- Administrator password
- How to create a daily
- How to enter sales
- How to close a daily
- How to view reports
- How to make backups

---

CRITICAL FINAL INSTRUCTION

Do not simplify this project into a basic spreadsheet.

Do not remove VBA.

Do not remove the UserForms.

Do not replace the two-workbook architecture with one workbook.

Do not create only a visual dashboard.

Build the actual working application.

The final result must behave like a small offline sales-management program built inside Excel.

PROJECT NAME:

النيال PRO

PRIMARY LANGUAGE:

Arabic

PLATFORM:

Microsoft Excel

TARGET:

Excel 2007 or later

ARCHITECTURE:

Two linked XLSM workbooks + VBA + UserForms + protected data + administrator authentication + daily closing + reports.
