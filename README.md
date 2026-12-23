# Salamtak Pharmacies: H1 2026 Sales Analysis

One trustworthy workbook for the first half of 2026: cleaned data, a proper data model, analysis that answers the Operations Director's questions, a one-page interactive dashboard, and a short insights memo.

**Client:** Salamtak Pharmacies (10 branches across Cairo, Giza and Alexandria)
**Requested by:** Eman Shawky, Operations Director
**Period:** January to June 2026
**Tools:** Microsoft Excel only (Power Query, Power Pivot / Data Model, DAX, PivotTables, slicers, conditional formatting). No Python or Power BI.

---

## 1. The problem

Every month the POS system exports a sales file and the branch managers argue about it: branch names are typed differently, dates come in three formats, some prices are missing, returns are mixed in with sales, and some transactions appear twice. The monthly review turns into a debate about the data instead of decisions.

The goal is a single source of truth, built so that every cleaning step is repeatable on the next export.

## 2. Deliverables and folder structure

```
salamtak_h1_2026/
|-- salamtak_h1_2026.xlsx     the analysis workbook
|-- insights_memo.pdf         2-page memo with five number-backed recommendations
|-- README.md                 this file
|-- Dashboard/                screenshots of the dashboard with slicers in use
|   |-- dashboard_1.png
|   |-- dashboard_2.png
|   |-- dashboard_3.png
|   `-- dashboard_4.png
|-- Images/
|   `-- model.jpg             Power Pivot Diagram View
`-- data/                     source files supplied by the client
    |-- branches-csv.csv
    |-- monthly_targets-csv.csv
    |-- products-csv.csv
    `-- sales_transactions_raw-csv.csv
```

Sheets inside the workbook:

| Sheet         | Content                                             |
| ------------- | --------------------------------------------------- |
| `Raw`         | Untouched copy of the POS export                    |
| `Data issues` | Every problem found: type, count, example, fix      |
| `Clean`       | Cleaned sales table (output of Power Query)         |
| `Model`       | Tables, relationships, calculated columns, measures |
| `Analysis`    | PivotTables that answer the business questions      |
| `Dashboard`   | One-page interactive dashboard                      |
| `months`      | Helper table behind the Month slicer                |

Source files in `data/`: `sales_transactions_raw-csv.csv` (9,150 rows), `products-csv.csv` (54 products), `branches-csv.csv` (10 branches), `monthly_targets-csv.csv` (60 rows: 10 branches x 6 months).

## 3. Data cleaning (Power Query)

The raw export is loaded twice: once untouched into the `Raw` sheet (no transformations, no type detection), and once as a query that is cleaned step by step. The cleaning steps are recorded in Power Query, so refreshing the workbook with a new export repeats them automatically.

### 3.1 Issues found and fixed

| #   | File     | Column                                               | Issue                                                                        | Rows                           | Fix                                                                                                                 |
| --- | -------- | ---------------------------------------------------- | ---------------------------------------------------------------------------- | ------------------------------ | ------------------------------------------------------------------------------------------------------------------- |
| 1   | sales    | `date`                                               | Three date formats stored as text: `yyyy-mm-dd`, `dd/mm/yyyy`, `d-Mon-yyyy`  | 2,798 non-ISO                  | Custom column with `try ... otherwise` and an explicit format and `en-GB` culture per pattern, then type Date       |
| 2   | sales    | `branch`                                             | 30 spellings for 10 branches (lower case, trailing spaces, " Branch" suffix) | 1,804                          | Trim, remove " Branch", Capitalize Each Word, then fix "6Th Of October" to "6th of October" to match `branches.csv` |
| 3   | sales    | `payment_method`                                     | Same method in upper and normal case                                         | 678                            | Lowercase, then Capitalize Each Word (5 methods remain)                                                             |
| 4   | sales    | `transaction_id`                                     | Duplicate transactions, identical in every column                            | 120                            | Remove Duplicates on `transaction_id` (9,150 to 9,030 rows)                                                         |
| 5   | sales    | `unit_price_egp`                                     | Blank unit price                                                             | 275 (271 after de-duplication) | Merge with `products` on `product_id`; if the price is null, use `list_price_egp`                                   |
| 6   | sales    | `quantity`                                           | Negative quantities are returns mixed with sales                             | 155 (152 after de-duplication) | Kept, and flagged with a new column `record_type` (`Return` if quantity < 0, else `Sale`)                           |
| 7   | sales    | `date`, `quantity`, `unit_price_egp`, `discount_pct` | Numbers and dates imported as text                                           | all rows                       | Changed type (Date, Whole Number, Decimal Number)                                                                   |
| 8   | targets  | `target_revenue_egp`, `month`                        | Imported as text                                                             | 60                             | Whole Number, Date                                                                                                  |
| 9   | products | `unit_cost_egp`, `list_price_egp`                    | Imported as text                                                             | 54                             | Decimal Number, Whole Number (checked: no list price has decimals)                                                  |
| 10  | branches | `opened_on`, `area_sqm`                              | Imported as text                                                             | 10                             | Date, Whole Number                                                                                                  |

Checked and found clean: `customer_type` (Walk-in, Delivery, Insurance), every `product_id` exists in `products`, discounts are only 0, 5, 10, 15 (10% and 15% occur only for Insurance customers), and every unit price that is present equals the list price.

### 3.2 Column added for the model

`month` in the sales table is the first day of the sale month (`Date.StartOfMonth`). It matches `month` in the targets table through the `months` table.

### 3.3 Validation after cleaning

| Check                            | Expected                             |
| -------------------------------- | ------------------------------------ |
| Rows in `sales`                  | 9,030                                |
| `branch` distinct values         | 10                                   |
| `payment_method` distinct values | 5                                    |
| `unit_price` empty values        | 0%                                   |
| `date` range                     | 1 Jan 2026 to 30 Jun 2026, no errors |
| `record_type` = Return           | 152                                  |

The full list with examples is on the **Data issues** sheet, together with a row reconciliation (9,150 raw rows, 120 duplicates removed, 9,030 clean rows).

## 4. Data model (Power Pivot)

A star schema: one fact table, three dimension tables (including a small months table) and a targets table.

| Table                        | Role                                   | Key                     |
| ---------------------------- | -------------------------------------- | ----------------------- |
| `sales_transactions_raw-csv` | Fact (one row per cleaned transaction) | `transaction_id`        |
| `products-csv`               | Dimension                              | `product_id`            |
| `branches-csv`               | Dimension                              | `branch_name`           |
| `monthly_targets-csv`        | Targets                                | `branch_name` + `month` |
| `months`                     | Calendar dimension (Jan to Jun 2026)   | `month_start`           |

### Relationships (all one-to-many, single direction, active)

| From (one side)             | To (many side)                           |
| --------------------------- | ---------------------------------------- |
| `branches-csv[branch_name]` | `sales_transactions_raw-csv[branch]`     |
| `products-csv[product_id]`  | `sales_transactions_raw-csv[product_id]` |
| `branches-csv[branch_name]` | `monthly_targets-csv[branch_name]`       |
| `months[month_start]`       | `sales_transactions_raw-csv[month]`      |
| `months[month_start]`       | `monthly_targets-csv[month]`             |

The `months` table exists because the targets are set per branch and month. Without it, a Month slicer built from the targets table filtered only the targets, and target attainment came out wrong (for example 661% instead of 95.2% for May).

### Calculated columns (in the sales table)

| Column                       | Formula                                                     | Meaning                                                                                 |
| ---------------------------- | ----------------------------------------------------------- | --------------------------------------------------------------------------------------- |
| `revenue_after_discount_egp` | `=[quantity] * [unit_price] * (1 - [discount_pct]/100)`     | Money collected after the discount                                                      |
| `cost_egp`                   | `=[quantity] * RELATED('products-csv'[unit_cost_egp])`      | What the pharmacy paid the supplier                                                     |
| `gross_margin_egp`           | `=[revenue_after_discount_egp] - [cost_egp]`                | Profit on the transaction                                                               |
| `margin_pct`                 | `=DIVIDE([gross_margin_egp], [revenue_after_discount_egp])` | Margin on that row (do not sum or average it in a PivotTable; use the Margin % measure) |

Worked example: product P001 (Amoxicillin), quantity 2, unit price 85, 15% insurance discount, unit cost 72.5. Revenue = 2 x 85 x 0.85 = 144.5; cost = 145; margin = -0.5.

Returns have negative quantity, so they reduce revenue, cost and margin automatically.

### Measures

| Measure          | Formula                                                                                                                                                            | Description                                                                                                                                                     |
| ---------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Revenue`        | `=SUM([revenue_after_discount_egp])`                                                                                                                               | Total money collected after discounts, with returns already subtracted                                                                                          |
| `Gross Margin`   | `=SUM([gross_margin_egp])`                                                                                                                                         | Total profit: revenue after discount minus cost of goods sold                                                                                                   |
| `Margin %`       | `=DIVIDE([Gross Margin], [Revenue])`                                                                                                                               | Gross margin as a share of revenue, for whatever branch, month or category is selected                                                                          |
| `Returns Rate`   | `=DIVIDE( -CALCULATE([Revenue], 'sales_transactions_raw-csv'[record_type] = "Return"), CALCULATE([Revenue], 'sales_transactions_raw-csv'[record_type] = "Sale") )` | Value of returned goods divided by value of sales before returns                                                                                                |
| `Attain %`       | `=IF( ISFILTERED('sales_transactions_raw-csv'[customer_type]), BLANK(), DIVIDE([Revenue], SUM('monthly_targets-csv'[target_revenue_egp])) )`                       | Revenue divided by the monthly target for the same branches and months. Blank when customer type is filtered, because targets are set per branch and month only |
| `Discount Given` | `=SUMX('sales_transactions_raw-csv', [quantity] * [unit_price] * [discount_pct] / 100)`                                                                            | Money given away in discounts. Filter `customer_type` = Insurance for insurance discounts                                                                       |

The `Model` sheet documents the tables, relationships, columns and measures, together with a screenshot of the Diagram View.

![Data model](Images/model.jpg)

## 5. Analysis (PivotTables)

All PivotTables read from the Data Model on the `Analysis` sheet. They answer the questions in the brief:

| Question                                       | PivotTable                                                                                       |
| ---------------------------------------------- | ------------------------------------------------------------------------------------------------ |
| Revenue, gross margin and margin % by branch   | Branch report: Revenue, Gross Margin, Margin %, Target, Attain %, Returns Rate per branch        |
| The same by month                              | Revenue, Gross Margin and Margin % by Month                                                      |
| Target attainment per branch per month         | `Attain %` per branch, which responds to the Month slicer (blank when Customer type is filtered) |
| Top 10 products by revenue                     | Product names, Top 10 filter on Revenue                                                          |
| Top 10 products by gross margin                | Product names, Top 10 filter on Gross Margin                                                     |
| Category mix per branch                        | Branch by category, shown as % of parent row total                                               |
| Payment-method trend over six months           | Payment method by month, as revenue and as % of column total                                     |
| Returns rate per branch                        | `Returns Rate` by branch; a companion table shows sales versus returns value                     |
| Revenue given away through insurance discounts | `Discount Given` by branch, filtered to customer type Insurance                                  |

## 6. Dashboard

A one-page, one-screen dashboard on a single colour scheme from the Excel palette.

- **KPI cards:** Revenue (EGP), Gross margin %, Target attainment, Returns rate. They read from a small PivotTable (values only, no rows or columns) that is connected to all three slicers, so they react to every filter. The Target attainment card reads the `Attain %` measure from that PivotTable and shows **N/A**, with the note "Not available for this filter", when Customer type is filtered.
- **Charts:** monthly revenue and gross margin, branch revenue and gross margin, revenue share by category, category mix by branch (100% stacked), monthly gross margin % trend.
- **Branch table:** revenue, margin %, target, attainment and returns rate per branch, linked as a picture from the `Analysis` sheet. Attainment is coloured:

  | Colour | Meaning      | Fill     |
  | ------ | ------------ | -------- |
  | Red    | below 95%    | `F4B6B0` |
  | Amber  | 95% to 99.9% | `FBE3B1` |
  | Green  | 100% or more | `BFE3C6` |

  Blank attainment cells are not coloured. The Grand Total row is deliberately not coloured, because it is not a branch.

- **Slicers:** City (from `branches-csv`), Customer type (from the sales table) and Month (from `months`), all connected to every PivotTable through Report Connections.

### How to use it

1. Click any combination of City, Customer type and Month. Click the red filter icon on a slicer to clear it.
2. Read the KPI cards, then the branch table to see which branches are red or amber.
3. To see target attainment, clear the Customer type slicer.

### Test values

| Selection                             | Revenue   | Gross margin | Attainment | Returns rate |
| ------------------------------------- | --------- | ------------ | ---------- | ------------ |
| No filters                            | 3,033,440 | 22.9%        | 98.4%      | 1.8%         |
| May only                              | 436,783   | 21.9%        | 95.2%      | 1.7%         |
| Cairo + Giza, Walk-in + Delivery, May | 283,053   | 24.1%        | N/A        | 2.5%         |

### Screenshots

![Dashboard 1](Dashboard/dashboard_1.png)

![Dashboard 2](Dashboard/dashboard_2.png)

![Dashboard 3](Dashboard/dashboard_3.png)

![Dashboard 4](Dashboard/dashboard_4.png)

## 7. Key findings

- H1 revenue **EGP 3,033,440**, gross margin **EGP 694,157 (22.9%)**, **98.4%** of the EGP 3,082,200 target. Nine of ten branches are below target; only Mohandessin (101.1%) is above.
- April and May account for 95% of the EGP 48,760 shortfall. Heliopolis (96.6%) and Sidi Gaber (96.6%) have the largest gaps.
- Insurance discounts gave away EGP 60,158, which is 88% of all discounts; the 15% tier alone cost EGP 36,546.
- Returns rate is 1.8% overall but 3.5% at Zamalek and 3.2% at Mohandessin.
- Baby Care is 16.4% of revenue at a 10.9% margin; Personal Care earns 37.5%.
- The raw file's duplicates (+EGP 44,251) and blank prices (-EGP 78,730) partly cancelled, so the raw total looked plausible while every branch and month was wrong.

The five recommendations, each backed by a number, are in `insights_memo.pdf`.

## 8. How to refresh with a new export

1. Replace the CSV files in `data/`, keeping the same names. Power Query stores full file paths, so after moving or renaming the folder, update them under **Data > Get Data > Data Source Settings > Change Source**.
2. **Data > Refresh All.**
3. Check the validation table in section 3.3 and the reconciliation on the `Data issues` sheet.
4. If a new branch spelling appears, `branch` will have more than 10 distinct values; add a Replace Values step for it.
