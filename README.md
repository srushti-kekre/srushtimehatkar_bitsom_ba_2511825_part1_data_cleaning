# Business Data Cleaning, Validation & Excel Reporting

**Student:** Srushti Mehatkar  
**Student ID:** bitsom_ba_2511825  
**Required repository name:** `srushtimehatkar_bitsom_ba_2511825_part1_data_cleaning`

## Problem Summary

This project cleans and validates retail order-level sales data exported from multiple internal systems. The raw workbook contains inconsistent text formatting, mixed date formats, duplicate records, missing values, invalid discounts, calculation mismatches, and order/payment status exceptions.

The final output preserves the original file and provides an analysis-ready workbook, a detailed data quality report, pivot summary reports, a cleaning log, and screenshots.

## Dataset Description

- Raw workbook: `data/raw_orders.xlsx`
- Raw records: **932**
- Raw columns: **21**
- Retained records after exact duplicate removal: **912**
- Final completed-sales eligible records: **562**
- Date coverage: 2024–2025
- Additional source sheet: `business_rules`

## Tools Used

- Microsoft Excel-compatible `.xlsx` workbooks
- Excel formulas for calculated fields
- Excel tables, filters, sorting, conditional formatting, and charts
- Markdown for documentation
- Python-assisted data preparation and validation for reproducible reporting

## Cleaning Steps Performed

1. Preserved the raw workbook without modification.
2. Standardized spacing and case in customer and categorical fields.
3. Converted mixed date formats into consistent Excel dates.
4. Calculated shipping delays and flagged negative delays.
5. Removed exact duplicate copies and retained conflicting duplicates for review.
6. Filled missing region and ship mode values as `Unknown`.
7. Standardized and validated discount values.
8. Recalculated sales, profit, and profit margin.
9. Classified each record as `Clean`, `Warning`, or `Invalid`.
10. Created an eligibility flag for final completed-sales reporting.

## Business Rules Applied

- Region and ship mode blanks were filled as `Unknown`.
- Missing discount was treated as zero only when all other sales inputs were valid.
- Discount range was assumed to be 0%–50%.
- Negative and above-range discounts were flagged Invalid.
- Cancelled, failed-payment, refunded, returned, pending, invalid, and conflicting duplicate records were excluded from completed-sales summaries.
- Refunded orders were summarized separately.
- Ship dates earlier than order dates were flagged Invalid.
- Exact duplicate copies were removed; conflicting duplicate order IDs were retained.
- A ₹0.02 tolerance was used for sales/profit calculation mismatch checks.

## Data Quality Summary

| Metric | Count |
|---|---:|
| Raw records | 932 |
| Exact duplicate copies removed | 20 |
| Conflicting duplicate order IDs | 12 |
| Clean records | 741 |
| Warning records | 98 |
| Invalid records | 73 |
| Invalid discount records | 30 |
| Ship-date sequence issues | 21 |
| Calculation mismatch records | 53 |
| Failed-payment/Completed inconsistencies | 2 |

Detailed issue registers are available in `outputs/data_quality_report.xlsx`.

## Calculated Columns

- `cleaned_discount`
- `calculated_sales`
- `calculated_profit`
- `profit_margin`
- `shipping_delay_days`
- `order_month`
- `order_year`
- `data_quality_flag`

Additional audit columns include `duplicate_flag`, `include_in_completed_sales`, `refund_flag`, `validation_notes`, and `source_row_number`.

## Pivot Summary Reports

`outputs/pivot_summary.xlsx` includes:

1. Sales and profit by region
2. Sales and profit by category and sub-category
3. Completed order count by ship mode
4. Profit margin by customer segment
5. Refunded, cancelled, and failed orders by region
6. Monthly sales trend

The region and category reports are sorted in descending performance order and all summary tables include filters.

## Key Business Insights

- Validated completed sales total **₹5,529,531.63**, with calculated profit of **₹1,617,248.42** and an overall margin of **29.25%**.
- **South** is the top region by validated completed sales at **₹1,458,576.87**.
- **Technology / Copiers** is the strongest category/sub-category combination by calculated profit at **₹184,165.27**.
- **Home Office** has the highest weighted segment margin at **30.12%**.
- **2025-02** is the peak month, with validated completed sales of **₹394,995.69**.
- The dataset contains **71 refunded**, **145 cancelled**, and **69 failed-payment** records for separate operational review.

## Assumptions and Limitations

- Slash dates were interpreted as `MM/DD/YYYY`; hyphen dates as `DD-MM-YYYY`.
- The maximum allowed discount was assumed to be 50%.
- Conflicting duplicate order IDs were not resolved because no source-system priority was provided.
- No external master data was available to validate customer, product, or location values.
- Raw sales/profit values remain available for audit, while calculated values are used in reporting.

## Screenshots Included

- `screenshots/raw_data_preview.png`
- `screenshots/cleaned_data_preview.png`
- `screenshots/pivot_summary_1.png`
- `screenshots/pivot_summary_2.png`

## Repository Structure

```text
srushtimehatkar_bitsom_ba_2511825_part1_data_cleaning/
├── data/
│   ├── raw_orders.xlsx
│   └── cleaned_orders.xlsx
├── outputs/
│   ├── data_quality_report.xlsx
│   ├── pivot_summary.xlsx
│   └── cleaning_log.md
├── screenshots/
│   ├── raw_data_preview.png
│   ├── cleaned_data_preview.png
│   ├── pivot_summary_1.png
│   └── pivot_summary_2.png
└── README.md
```
