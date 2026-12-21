# PR. 1 Fundamental Booster — Spreadsheet & Data Analysis Project

##  Project Overview
**PR. 1 Fundamental Booster** is a comprehensive spreadsheet analysis project demonstrating core-to-advanced Excel and Google Sheets formulas. The workbook is organized across structured worksheets covering academic grading, sales analytics, and HR/employee records using dynamic lookups, conditional logic, text manipulation, date/time calculations, and financial rounding.

---

##  Workbook Structure
The workbook (`PR_1_Fundamental_Booster_Completed.xlsx`) contains four worksheets:

1. **`Project Instructions`**: Complete task checklist mapping all 23 project requirements to their exact worksheet and cell coordinates.
2. **`Students Grade`**: Student performance tracking, grade classification, conditional counts/averages, ID-based lookups, and dynamic filtering.
3. **`Sales Data`**: Transaction-level revenue calculations, tiered discounts, tax modeling, multi-criteria aggregations, 2-way matrix lookups, and dynamic range formulas.
4. **`Employee Data`**: String parsing, case standardization, age and tenure calculations, and flexible employee record lookups.

---

##  Functions & Features Implemented

### 1. Formatting & Cell Referencing
* **Formatting**: Applied bold/italic typography, custom currency formatting (`$#,##0.00`), percentage formatting (`0.0%`), and ISO date formatting (`yyyy-mm-dd`).
* **Relative vs. Absolute References**: Used mixed/absolute references (e.g., `$B$3`) to lock fixed parameters like tax rates and score thresholds while dragging formulas across rows.

### 2. Logical & Conditional Formulas
* **Nested `IF`**: Classified student letter grades (`A` through `F`) based on average scores and calculated tiered sales discounts (`5%`, `10%`, `15%`) based on order thresholds.
* **`IF` with `AND` / `OR`**:
  * Flagged students scoring `>80` in both Math and Science using `IF(AND(...))`.
  * Determined discount eligibility for high-value orders (`>$500`) or specific product categories (`Laptop`) using `IF(OR(...))`.

### 3. Conditional Aggregations
* **`COUNTIFS`**: Counted the total number of students scoring above `50` in Math.
* **`SUMIFS`**: Aggregated total revenue filtered simultaneously by specific `Region` (`North`) and `Product` (`Laptop`).
* **`AVERAGEIFS`**: Calculated the mean score exclusively for students achieving an average above `60`.

### 4. Lookup & Reference Functions
* **`VLOOKUP`**: Fetched student names by `Student ID` and retrieved product prices using `Product Code`.
* **`INDEX` & `MATCH`**:
  * Built a 2-way lookup matrix to retrieve sales figures dynamically by `Salesperson` and `Month`.
  * Extracted employee departments dynamically without left-to-right column restrictions.
* **`XLOOKUP`**: Performed reverse and unsorted lookups for employee salaries, employee names, and latest salesperson transactions.
* **`XMATCH`**: Located the exact relative position of specific products within the sales list.
* **`INDIRECT` & `OFFSET`**:
  * Referenced cell ranges dynamically from text inputs using `INDIRECT`.
  * Calculated rolling sums of the last 5 sales entries using `OFFSET` and `COUNTA`.

### 5. Text, Date/Time, Math & Dynamic Array Functions
* **Text Functions**: Extracted first names from full names via `LEFT` + `FIND`, and standardized text casing with `UPPER` and `LOWER`.
* **Date & Time Functions**: Computed employee ages from Date of Birth using `DATEDIF(..., TODAY(), "Y")` and calculated total tenure in days using `DAYS`.
* **Math Functions**: Applied `ROUND`, `CEILING`, and `FLOOR` for tax-inclusive pricing and `$10`-increment financial rounding.
* **Dynamic Arrays (`FILTER`)**: Automatically extracted a clean sub-table of top-performing students scoring above `80`.

---

##  How to Use
1. Open `PR_1_Fundamental_Booster_Completed.xlsx` in **Microsoft Excel (2021 / 365)** or upload it directly to **Google Sheets**.
2. Cells highlighted in **light yellow** represent interactive input parameters (such as lookup IDs, target salesperson/month, or dynamic range strings)—change any yellow input cell to test live formula updates.
3. Refer to the **`Project Instructions`** tab for quick navigation to any specific formula implementation.
