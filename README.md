# ASSISGNMENT-1
DATA SET from DATASET SHEET
# Excel Data Exploration & Conditional Aggregation (`SUMIF` & `COUNTIF`)

## 📌 Project Overview
This assignment focuses on exploring a retail product dataset in Microsoft Excel and performing conditional aggregations across worksheets using `SUMIF` and `COUNTIF` formulas. The goal is to summarize product counts, total quantities, and total pricing across categories from a master data sheet (`Sheet1`) into a summary sheet (`Sheet2`).

## 📂 Dataset Summary
The dataset (`Sheet1`) contains **34 product records** across multiple categories, brands, price tiers, and countries, with fields including:
- **Identifiers & Dates:** `Product ID` (e.g., `28-JAN-US`), `DAY`, `MONTH`, `Country Code`
- **Product Details:** `Product Name`, `Brand Name`, `Category` (`Electronics`, `Fashion`, `Kitchen`, `Outdoor`, `Accessories`)
- **Pricing & Volume Metrics:** `Price ($)`, `Quantity`, `Price Range`, `Total Quantity`, `Quality Status`, `Number Of products`, `Total Price`

## 🛠️ Excel Techniques & Formulas Used

### 1. Cross-Sheet `SUMIF` (Total Price by Category)
To calculate the total price for a specific category (such as **Electronics**) in `Sheet2` using data from `Sheet1`:

`=SUMIF(Sheet1!$F$2:$F$35, "Electronics", Sheet1!$D$2:$D$35)`

Or dynamically referencing a category label in cell `A2` of `Sheet2`:

`=SUMIF(Sheet1!$F$2:$F$35, A2, Sheet1!$D$2:$D$35)`

- **Criteria Range (`Sheet1!$F$2:$F$35`):** Category column in `Sheet1` (locked with `$` for clean dragging).
- **Criteria (`"Electronics"` or `A2`):** Target category filter.
- **Sum Range (`Sheet1!$D$2:$D$35`):** `Price ($)` column summed when the condition matches.

### 2. Cross-Sheet `COUNTIF` (Record Count by Category)
To count how many entries belong to a specific category in `Sheet2`:

`=COUNTIF(Sheet1!$F$2:$F$35, A2)`

- **Range (`Sheet1!$F$2:$F$35`):** Category column evaluated against the criteria.
- **Criteria (`A2`):** Category name being counted.

## 📊 Sample Summary Structure (`Sheet2`)

| Category | Count (`COUNTIF`) | Total Price (`SUMIF` on `Price ($)`) | Total Quantity (`SUMIF` on `Quantity`) |
| :--- | :--- | :--- | :--- |
| Electronics | `=COUNTIF(Sheet1!$F$2:$F$35, A2)` | `=SUMIF(Sheet1!$F$2:$F$35, A2, Sheet1!$D$2:$D$35)` | `=SUMIF(Sheet1!$F$2:$F$35, A2, Sheet1!$E$2:$E$35)` |
| Fashion | `=COUNTIF(Sheet1!$F$2:$F$35, A3)` | `=SUMIF(Sheet1!$F$2:$F$35, A3, Sheet1!$D$2:$D$35)` | `=SUMIF(Sheet1!$F$2:$F$35, A3, Sheet1!$E$2:$E$35)` |
| Kitchen | `=COUNTIF(Sheet1!$F$2:$F$35, A4)` | `=SUMIF(Sheet1!$F$2:$F$35, A4, Sheet1!$D$2:$D$35)` | `=SUMIF(Sheet1!$F$2:$F$35, A4, Sheet1!$E$2:$E$35)` |
| Outdoor | `=COUNTIF(Sheet1!$F$2:$F$35, A5)` | `=SUMIF(Sheet1!$F$2:$F$35, A5, Sheet1!$D$2:$D$35)` | `=SUMIF(Sheet1!$F$2:$F$35, A5, Sheet1!$E$2:$E$35)` |
| Accessories | `=COUNTIF(Sheet1!$F$2:$F$35, A6)` | `=SUMIF(Sheet1!$F$2:$F$35, A6, Sheet1!$D$2:$D$35)` | `=SUMIF(Sheet1!$F$2:$F$35, A6, Sheet1!$E$2:$E$35)` |

## 💡 Key Takeaways
- Using absolute references (`$`) prevents range shifts when filling formulas down across rows.
- Structuring summary tables on a dedicated sheet (`Sheet2`) keeps raw source data (`Sheet1`) intact and auditable.
- Dynamic cell references (`A2`, `A3`, etc.) make summary tables easier to scale and maintain than hardcoding text strings.

## 📁 Repository Contents
- Excel workbook (`.xlsx`) containing raw data (`Sheet1`) and summary calculations (`Sheet2`)
- `README.md` — Project documentation and formula reference
```[cite: 1, 2]
