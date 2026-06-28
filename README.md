# Part 1: Business Data Cleaning, Validation & Excel Reporting

**Student:** Srushti Mehatkar  
**Student ID:** bitsom_ba_2511825  
**GitHub:** [srushti-kekre](https://github.com/srushti-kekre/srushtimehatkar_bitsom_ba_2511825_part1_data_cleaning)

## Problem Summary
A retail company exported order-level sales data from multiple systems. The dataset contained formatting inconsistencies, duplicate records, invalid discounts, date issues, and business-rule violations. The goal was to produce an analysis-ready dataset and summary reports for business review.

## Dataset Description
- **Source file:** `data/raw_orders.xlsx`
- **Cleaned file:** `data/cleaned_orders.xlsx`
- **Records:** 932 raw rows -> 912 cleaned rows
- **Fields:** order details, customer attributes, product hierarchy, pricing, discount, sales, cost, profit, payment status, and order status

## Tools Used
- Python (`pandas`, `openpyxl`, `matplotlib`)
- Excel-compatible workbooks for quality reporting and pivot summaries

## Cleaning Steps Performed
1. Preserved the raw file unchanged.
2. Standardized text fields using trim, case normalization, and category mapping.
3. Parsed mixed date formats into consistent dates.
4. Removed exact duplicates and identical duplicate order IDs.
5. Flagged conflicting duplicate order IDs for review.
6. Applied missing-value and discount business rules.
7. Created calculated sales, profit, margin, shipping delay, month, year, and quality flag columns.
8. Built data quality and pivot summary reports.

## Business Rules Applied
- Missing `region` and `ship_mode` filled as `Unknown` and flagged.
- Missing `discount` filled with `0` only when all other sales fields were valid.
- Negative or above-range discounts flagged as invalid.
- Cancelled and failed-payment orders excluded from completed sales pivots.
- Refunded/cancelled/failed orders summarized separately.

## Summary of Data Quality Issues Found
- Exact duplicate rows: **20**
- Duplicate order IDs: **12**
- Conflicting duplicate order ID groups: **12**
- Clean / Warning / Invalid records: **756 / 83 / 73**

## Summary of Final Pivot Reports
- Sales and profit by region
- Sales and profit by category and sub-category
- Order count by ship mode
- Profit margin by customer segment
- Refunded, cancelled, and failed orders by region
- Monthly sales trend for completed paid orders

## Key Business Insights
- North and West regions generate the highest completed sales among valid paid orders.
- Office Supplies and Technology categories contribute the largest share of completed profit.
- Consumer and Small Business segments show the strongest average profit margins.
- Cancelled, returned, failed, and refunded orders are concentrated enough to require separate monitoring by region.
- Discount and shipping anomalies are limited but should be excluded from executive sales totals.

## Assumptions and Limitations
- Maximum allowed discount treated as 50%.
- Conflicting duplicate order IDs were flagged rather than silently deleted.
- Completed sales analysis uses cleaned calculated fields for paid, completed orders only.

## Screenshots Included
- `screenshots/raw_data_preview.png`
- `screenshots/cleaned_data_preview.png`
- `screenshots/pivot_summary_1.png`
- `screenshots/pivot_summary_2.png`
