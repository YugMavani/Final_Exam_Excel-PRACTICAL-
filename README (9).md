# Retail Sales Analysis: Excel Practical Exam

**File:** `Practical_Exam_Excel___YUG__.xlsx`
**Author:** Yug

An Excel project that takes a raw FMCG (grocery and household products) sales export, cleans it, summarises it with pivot tables, and presents the results on an interactive dashboard.

---

## Dataset at a Glance

| Item | Detail |
|---|---|
| Orders | 194 (unique Order IDs, ORD-1001 to ORD-1194) |
| Period | January to October 2026 |
| Products | 15 SKUs across 9 categories |
| Geography | 8 states, 10 cities, 4 regions (North, South, East, West) |
| Customer types | Regular, Wholesale, Member, Walk-in |
| Payment modes | Cash, Credit Card, Debit Card, UPI |

---

## Workbook Structure

The workbook has five sheets.

| Sheet | Purpose |
|---|---|
| **Dashbord** | Final dashboard with KPI cards, 4 charts and slicers (the sheet name is spelled this way in the file) |
| **Pivot_table** | 6 pivot tables that feed the dashboard charts |
| **Cleaned_Sales_Data** | Cleaned dataset, stored as an Excel Table (`Table1`) with calculated columns |
| **Raw_Sales_Data** | Original, untouched export (15 columns) kept for reference |
| **formula** | Product master / lookup list: MRP, unit cost, GST rate and supplier for each Product_ID |

---

## Data Cleaning (Raw to Cleaned)

Steps applied to build `Cleaned_Sales_Data`:

- **Trimmed customer names.** Names with stray leading or trailing spaces are fixed in a new `Cleaned Name` column using `TRIM`.
- **Added `Salesman_name`.** A new column links each order to a salesperson.
- **Calculated `Net_sales`:** `Unit_Price_INR × Quantity`.
- **Calculated `Profit`:** `Net_sales − (Cost_Price_INR × Quantity)`.
- **Derived `month`:** `TEXT(Order_Date, "mmm")`, used for monthly trend analysis.
- **Converted the range to an Excel Table** (`Table1`, with the named range `cleaned_data`) so formulas and pivots expand automatically.

### Calculated columns (formulas)

| Column | Formula |
|---|---|
| Cleaned Name | `=TRIM(Table1[[#This Row],[Customer_Name]])` |
| Net_sales | `=Table1[[#This Row],[Unit_Price_INR]]*Table1[[#This Row],[Quantity]]` |
| Profit | `=Table1[[#This Row],[Net_sales]]-Table1[[#This Row],[Cost_Price_INR]]*Table1[[#This Row],[Quantity]]` |
| month | `=TEXT(Table1[[#This Row],[Order_Date]],"mmm")` |

---

## Dashboard

**KPI cards**

| Metric | Value |
|---|---|
| Total Sales | ₹3,89,232 |
| Total Regions | 4 |
| Total Profit | ₹68,102 |
| Total Orders | 194 |

**Charts (4)** are driven by the pivot tables.

**Slicers** let you filter the dashboard by:
- State
- Product Name
- Payment Mode
- Discount %

---

## Pivot Tables

| Pivot | What it shows |
|---|---|
| Sales by State | Sum of `Net_sales` per state |
| Sales by City | Sum of `Net_sales` per city |
| Sales by Region | Net sales for East, North, South, West |
| Product cost price | Cost price per product |
| Payment method | Total payment by Cash, Credit Card, Debit Card and UPI |
| Category quantity | Units sold per category |

### Headline findings

- **West** is the top region at ₹1,72,937, about 44% of total sales.
- **Gujarat** is the top state at ₹93,957, followed by Maharashtra (₹78,980) and Karnataka (₹62,741).
- **Bengaluru** is the top city at ₹62,741, followed by Surat and Delhi.
- **Snacks & Biscuits** is the top category by units sold (169), followed by Beverages (131) and Dairy & Bakery (122).
- **Debit Card** is the most-used payment method (₹1,05,530), narrowly ahead of Credit Card.

---

## How to Use

1. Open the file in **Microsoft Excel** (desktop recommended, since slicers need Excel 2013 or later).
2. Go to the **Dashbord** sheet and use the slicers to filter.
3. To refresh after changing the data, add rows to `Table1` on `Cleaned_Sales_Data`, then choose **Data → Refresh All**.

---

## Known Issues and Notes

- **Mixed date formats.** A few rows in `Cleaned_Sales_Data` hold the order date as text (`dd/mm/yyyy`) instead of a real date. For those rows the `month` column shows the date string rather than a month name. Convert them to proper dates to include them in monthly analysis.
- **Stray formula in the raw sheet.** `Raw_Sales_Data!C2` contains `=TRIM(C3)`, which looks like an accidental edit. Replace it with the original customer name.
- **Missing values in the raw data.** `Discount_Pct` is blank in 3 rows and `Payment_Mode` is blank in 5 rows.
- **Slicer compatibility.** Slicers are Excel-specific. They are removed or ignored in Google Sheets, LibreOffice and some online viewers.
- **Spelling.** The sheet is named `Dashbord` and one pivot header reads `Categry`. These do not affect the results, but you may want to correct them.

---

## Skills Demonstrated

Data cleaning · Excel Tables and structured references · Calculated columns · `TRIM`, `TEXT` · Pivot tables · Charts · Slicers · KPI dashboard design
