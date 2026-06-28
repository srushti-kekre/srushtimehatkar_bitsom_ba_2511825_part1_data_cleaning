# Cleaning Log

## Dataset and Scope

- Source file: `data/raw_orders.xlsx`
- Raw records: **932**
- Retained records after exact duplicate removal: **912**
- Raw file preservation: the original workbook was copied without modification and verified using SHA-256.
- Cleaning output: `data/cleaned_orders.xlsx`

## Issues Found

| Issue | Count |
|---|---:|
| Missing region values in raw data | 26 |
| Missing ship mode values in raw data | 22 |
| Missing discount values | 18 |
| Exact duplicate copies removed | 20 |
| Conflicting duplicate order IDs | 12 |
| Records within conflicting duplicate IDs | 24 |
| Negative discounts | 15 |
| Discounts above 50% | 15 |
| Ship dates earlier than order dates | 21 |
| Sales/profit mismatch records | 53 |
| Failed-payment records marked Completed | 2 |

## Cleaning Actions Performed

1. Preserved the original workbook as `raw_orders.xlsx`.
2. Trimmed leading and trailing spaces and collapsed repeated internal spaces.
3. Standardized customer names and categorical values to consistent title case.
4. Mapped equivalent variants such as `NORTH`, `north`, and ` North ` to `North`.
5. Converted supported date formats into consistent Excel dates formatted as `yyyy-mm-dd`.
6. Removed later copies of exact duplicate rows while retaining the first occurrence.
7. Retained all conflicting duplicate order IDs and marked them for review.
8. Filled missing region and ship mode values as `Unknown`.
9. Standardized text percentages such as `70%` to decimal values before validation.
10. Added formula-driven calculated fields for sales, profit, margin, shipping delay, month, and year.
11. Added record-level quality flags and validation notes.
12. Created completed-sales reporting controls and separate refund/status summaries.

## Business Rules Applied

- Missing region: filled as `Unknown` and classified as **Warning**.
- Missing ship mode: filled as `Unknown` and classified as **Warning**.
- Missing discount: treated as `0` only when quantity, unit price, sales, cost, and profit were all usable.
- Valid discount range: assumed to be **0% to 50% inclusive**.
- Negative or above-range discounts: retained for audit, classified as **Invalid**, and excluded from completed-sales pivots.
- Cancelled orders: excluded from completed-sales summaries.
- Failed payments: excluded from completed-sales summaries.
- Refunded payments: excluded from completed-sales summaries and reported separately.
- Ship date before order date: classified as **Invalid**.
- Exact duplicate: retain first occurrence, remove later identical copies.
- Conflicting duplicate order ID: retain all distinct records and flag all for review.
- Completed-sales eligibility: `payment_status = Paid`, `order_status = Completed`, record not Invalid, and no conflicting duplicate order ID.
- Calculation mismatch tolerance: **₹0.02** after rounding to two decimal places.

## Records Removed

- **20** exact duplicate copies were removed.
- No conflicting duplicate records were deleted.

## Records Flagged

| Quality flag | Records |
|---|---:|
| Clean | 741 |
| Warning | 98 |
| Invalid | 73 |

## Assumptions

- Slash-formatted dates such as `08/31/2024` were interpreted as `MM/DD/YYYY`.
- Hyphen-formatted dates such as `28-11-2024` were interpreted as `DD-MM-YYYY`.
- ISO dates were interpreted as `YYYY-MM-DD`.
- Discounts from `0` to `0.50` were treated as valid.
- Weighted segment margin was calculated as total profit divided by total sales.
- Raw sales and profit were retained for audit; calculated values were used in reporting.

## Limitations

- Conflicting duplicate order IDs require source-system or business-owner confirmation.
- Status combinations other than the explicit failed-payment/completed conflict may reflect valid operational workflows and were not automatically rewritten.
- No external customer master, product master, or geographic reference data was available for cross-system validation.
- Data cleaning was limited to the supplied workbook and stated business rules.
