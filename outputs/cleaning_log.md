# Cleaning Log

## Issues Found
- Mixed date formats across order_date and ship_date
- Extra spaces and inconsistent casing in text fields
- Missing region and ship_mode values
- Missing, negative, percent-string, and above-range discounts
- Exact duplicate rows and duplicate order_id records
- Conflicting duplicate order_id values requiring review
- Ship dates earlier than order dates
- Sales and profit calculation mismatches
- Inconsistent order_status and payment_status labels

## Cleaning Actions Performed
- Preserved raw_orders.xlsx and wrote all transformations to cleaned_orders.xlsx
- Trimmed whitespace and standardized categorical text values
- Parsed dates into a consistent datetime format
- Filled missing region and ship_mode with Unknown and flagged rows
- Standardized discounts to decimal form; filled missing discount with 0 when sales fields were valid
- Removed exact duplicates and identical duplicate order_id rows
- Flagged conflicting duplicate order_id groups instead of deleting silently
- Created calculated sales, profit, margin, shipping delay, month, and year fields
- Assigned data_quality_flag as Clean, Warning, or Invalid

## Business Rules Applied
- Missing region -> fill Unknown and flag
- Missing ship_mode -> fill Unknown and flag
- Missing discount -> 0 only when quantity, unit_price, sales, cost, and profit are valid
- Negative discount -> invalid
- Discount above 50% -> invalid
- Cancelled orders excluded from completed sales pivots
- Failed payments excluded from completed sales pivots
- Refunded and cancelled orders summarized separately
- Ship date before order date -> invalid shipping record

## Assumptions Made
- Allowed discount range is 0% to 50% (0.5 decimal).
- Percent strings such as `70%` were converted to `0.70` before validation.
- US-style month/day/year was prioritized for ambiguous slash-separated dates because the source export mixed US and text formats.
- Completed sales pivots include only records with `order_status = Completed` and `payment_status = Paid`.
- Sales/profit mismatch tolerance is $1.00.

## Records Removed
- Exact duplicate rows removed: **20**
- Identical duplicate order_id rows removed: **0**
- Initial rows: **932** -> Final rows: **912**

## Records Flagged
- Conflicting duplicate order_id groups flagged for review: **12**
- Clean records: **756**
- Warning records: **83**
- Invalid records: **73**

## Limitations
- Conflicting duplicate order_id rows were not auto-resolved because business ownership is required to choose the correct record.
- Regression toward a single date interpretation may remain for a small number of ambiguous imported strings.
- Original source sales and profit values were retained even when calculated values differ, with mismatches flagged instead of overwritten.
