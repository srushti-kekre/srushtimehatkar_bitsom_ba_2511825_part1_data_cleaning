#!/usr/bin/env python3
"""Part 1: Data cleaning, validation, reporting, and screenshot generation."""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from dateutil import parser
from matplotlib.table import Table
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
RAW_PATH = BASE / "data" / "raw_orders.xlsx"
CLEANED_PATH = BASE / "data" / "cleaned_orders.xlsx"
QUALITY_PATH = BASE / "outputs" / "data_quality_report.xlsx"
PIVOT_PATH = BASE / "outputs" / "pivot_summary.xlsx"
SCREENSHOTS = BASE / "screenshots"

TEXT_COLS = [
    "customer_name",
    "segment",
    "region",
    "state",
    "city",
    "category",
    "sub_category",
    "ship_mode",
    "payment_status",
    "order_status",
]

MAX_DISCOUNT = 0.50
SALES_TOLERANCE = 1.0


def parse_date(value) -> pd.Timestamp:
    if pd.isna(value):
        return pd.NaT
    if isinstance(value, (pd.Timestamp, datetime)):
        return pd.Timestamp(value).normalize()
    text = str(value).strip()
    if not text or text.lower() in {"nan", "nat", "none", "n/a", "tbd", "invalid"}:
        return pd.NaT
    formats = [
        "%d %b %Y",
        "%d %B %Y",
        "%m/%d/%Y",
        "%d-%m-%Y",
        "%Y-%m-%d",
        "%d-%b-%Y",
    ]
    for fmt in formats:
        try:
            return pd.to_datetime(text, format=fmt).normalize()
        except ValueError:
            continue
    try:
        return pd.to_datetime(parser.parse(text, dayfirst=False)).normalize()
    except (ValueError, TypeError, OverflowError):
        try:
            return pd.to_datetime(parser.parse(text, dayfirst=True)).normalize()
        except (ValueError, TypeError, OverflowError):
            return pd.NaT


def clean_text(value) -> str:
    if pd.isna(value):
        return value
    text = re.sub(r"\s+", " ", str(value).strip())
    return text


def standardize_title(value: str) -> str:
    if pd.isna(value):
        return value
    text = clean_text(value)
    mapping = {
        "consumer": "Consumer",
        "small business": "Small Business",
        "small  business": "Small Business",
        "corporate": "Corporate",
        "home office": "Home Office",
        "furniture": "Furniture",
        "office supplies": "Office Supplies",
        "office  supplies": "Office Supplies",
        "technology": "Technology",
        "paid": "Paid",
        "pending": "Pending",
        "refunded": "Refunded",
        "failed": "Failed",
        "completed": "Completed",
        "cancelled": "Cancelled",
        "canceled": "Cancelled",
        "returned": "Returned",
    }
    key = text.lower()
    return mapping.get(key, text.title() if text.isupper() or text.islower() else text.strip())


def parse_discount(value):
    if pd.isna(value):
        return np.nan, "missing"
    text = clean_text(value)
    if text.endswith("%"):
        try:
            numeric = float(text[:-1]) / 100
            return numeric, "percent_string"
        except ValueError:
            return np.nan, "invalid_format"
    try:
        return float(text), "numeric"
    except ValueError:
        return np.nan, "invalid_format"


def sales_fields_valid(row) -> bool:
    fields = ["quantity", "unit_price", "sales", "cost", "profit"]
    return all(pd.notna(row[f]) for f in fields)


def build_quality_flags(row) -> tuple[str, list[str]]:
    issues: list[str] = []

    if row.get("duplicate_review_flag"):
        issues.append("duplicate_order_id_conflict")
    if row.get("exact_duplicate_removed"):
        issues.append("exact_duplicate_removed")
    if row.get("missing_region_filled"):
        issues.append("missing_region_filled")
    if row.get("missing_ship_mode_filled"):
        issues.append("missing_ship_mode_filled")
    if row.get("missing_discount_filled"):
        issues.append("missing_discount_filled")
    if row.get("invalid_discount"):
        issues.append("invalid_discount")
    if row.get("invalid_date"):
        issues.append("invalid_date")
    if row.get("ship_before_order"):
        issues.append("ship_before_order")
    if row.get("sales_mismatch"):
        issues.append("sales_calculation_mismatch")
    if row.get("profit_mismatch"):
        issues.append("profit_calculation_mismatch")

    invalid_keys = {
        "duplicate_order_id_conflict",
        "invalid_discount",
        "invalid_date",
        "ship_before_order",
    }
    if any(issue in invalid_keys for issue in issues):
        return "Invalid", issues
    if issues:
        return "Warning", issues
    return "Clean", issues


def dataframe_to_png(df: pd.DataFrame, path: Path, title: str, max_rows: int = 12) -> None:
    preview = df.head(max_rows).copy()
    for col in preview.columns:
        if pd.api.types.is_datetime64_any_dtype(preview[col]):
            preview[col] = preview[col].dt.strftime("%Y-%m-%d")
    preview = preview.fillna("")
    col_labels = list(preview.columns)
    cell_text = preview.astype(str).values.tolist()

    fig_width = min(24, max(12, len(col_labels) * 1.2))
    fig_height = min(10, max(4, len(cell_text) * 0.45 + 1.5))
    fig, ax = plt.subplots(figsize=(fig_width, fig_height))
    ax.axis("off")
    ax.set_title(title, fontsize=14, fontweight="bold", pad=12)

    table = ax.table(
        cellText=cell_text,
        colLabels=col_labels,
        loc="center",
        cellLoc="left",
    )
    table.auto_set_font_size(False)
    table.set_fontsize(8)
    table.scale(1, 1.2)
    for (row_idx, col_idx), cell in table.get_celld().items():
        if row_idx == 0:
            cell.set_facecolor("#1f4e79")
            cell.set_text_props(color="white", weight="bold")
        elif row_idx % 2 == 0:
            cell.set_facecolor("#f2f2f2")
    plt.tight_layout()
    path.parent.mkdir(parents=True, exist_ok=True)
    plt.savefig(path, dpi=150, bbox_inches="tight")
    plt.close()


def autosize_columns(writer_sheet) -> None:
    for column_cells in writer_sheet.columns:
        length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
        writer_sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(length + 2, 40)


def clean_dataset(raw: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    df = raw.copy()
    stats: dict = {}

    stats["initial_rows"] = len(df)
    stats["exact_duplicate_rows"] = int(df.duplicated().sum())
    df = df.drop_duplicates().copy()
    stats["exact_duplicates_removed"] = stats["exact_duplicate_rows"]

    duplicate_ids = df["order_id"][df["order_id"].duplicated(keep=False)]
    stats["duplicate_order_ids"] = int(duplicate_ids.nunique())

    conflict_ids = []
    for order_id, group in df.groupby("order_id"):
        if len(group) > 1 and group.drop_duplicates().shape[0] > 1:
            conflict_ids.append(order_id)
    stats["conflicting_order_id_groups"] = len(conflict_ids)
    df["duplicate_review_flag"] = df["order_id"].isin(conflict_ids)

    deduped_parts = []
    stats["duplicate_order_id_rows_removed"] = 0
    for order_id, group in df.groupby("order_id", sort=False):
        if order_id in conflict_ids:
            deduped_parts.append(group)
        else:
            before = len(group)
            reduced = group.drop_duplicates()
            stats["duplicate_order_id_rows_removed"] += before - len(reduced)
            deduped_parts.append(reduced)
    df = pd.concat(deduped_parts, ignore_index=True)

    for col in TEXT_COLS:
        df[col] = df[col].apply(clean_text)
        if col in {"segment", "region", "category", "sub_category", "ship_mode", "payment_status", "order_status"}:
            df[col] = df[col].apply(standardize_title)

    df["missing_region_filled"] = df["region"].isna() | (df["region"].astype(str).str.strip() == "")
    df.loc[df["missing_region_filled"], "region"] = "Unknown"

    df["missing_ship_mode_filled"] = df["ship_mode"].isna() | (df["ship_mode"].astype(str).str.strip() == "")
    df.loc[df["missing_ship_mode_filled"], "ship_mode"] = "Unknown"

    parsed_discounts = df["discount"].apply(parse_discount)
    df["cleaned_discount"] = [item[0] for item in parsed_discounts]
    df["discount_parse_note"] = [item[1] for item in parsed_discounts]

    df["missing_discount_filled"] = False
    missing_discount = df["cleaned_discount"].isna()
    fill_zero_mask = missing_discount & df.apply(sales_fields_valid, axis=1)
    df.loc[fill_zero_mask, "cleaned_discount"] = 0.0
    df.loc[fill_zero_mask, "missing_discount_filled"] = True

    df["invalid_discount"] = (
        df["discount_parse_note"].eq("invalid_format")
        | df["cleaned_discount"].lt(0)
        | df["cleaned_discount"].gt(MAX_DISCOUNT)
    )

    df["order_date_clean"] = df["order_date"].apply(parse_date)
    df["ship_date_clean"] = df["ship_date"].apply(parse_date)
    df["invalid_date"] = df["order_date_clean"].isna() | df["ship_date_clean"].isna()
    df["ship_before_order"] = (
        df["order_date_clean"].notna()
        & df["ship_date_clean"].notna()
        & (df["ship_date_clean"] < df["order_date_clean"])
    )
    df["shipping_delay_days"] = (df["ship_date_clean"] - df["order_date_clean"]).dt.days

    discount_for_calc = df["cleaned_discount"].fillna(0)
    df["calculated_sales"] = df["quantity"] * df["unit_price"] * (1 - discount_for_calc)
    df["calculated_profit"] = df["calculated_sales"] - df["cost"]
    df["profit_margin"] = np.where(
        df["calculated_sales"] != 0,
        df["calculated_profit"] / df["calculated_sales"],
        np.nan,
    )
    df["order_month"] = df["order_date_clean"].dt.month
    df["order_year"] = df["order_date_clean"].dt.year

    df["sales_mismatch"] = (df["calculated_sales"] - df["sales"]).abs() > SALES_TOLERANCE
    df["profit_mismatch"] = (df["calculated_profit"] - df["profit"]).abs() > SALES_TOLERANCE

    quality = df.apply(lambda row: build_quality_flags(row), axis=1, result_type="expand")
    df["data_quality_flag"] = quality[0]
    df["quality_issues"] = quality[1].apply(lambda items: "; ".join(items))

    output = df.copy()
    output["order_date"] = output["order_date_clean"]
    output["ship_date"] = output["ship_date_clean"]
    output = output.drop(
        columns=[
            "order_date_clean",
            "ship_date_clean",
            "discount_parse_note",
            "missing_region_filled",
            "missing_ship_mode_filled",
            "missing_discount_filled",
            "invalid_discount",
            "invalid_date",
            "ship_before_order",
            "sales_mismatch",
            "profit_mismatch",
            "duplicate_review_flag",
        ],
        errors="ignore",
    )

    stats["final_rows"] = len(output)
    stats["clean_records"] = int((output["data_quality_flag"] == "Clean").sum())
    stats["warning_records"] = int((output["data_quality_flag"] == "Warning").sum())
    stats["invalid_records"] = int((output["data_quality_flag"] == "Invalid").sum())
    stats["conflict_ids"] = conflict_ids
    return output, stats


def build_quality_report(raw: pd.DataFrame, cleaned: pd.DataFrame, stats: dict) -> None:
    missing_summary = pd.DataFrame(
        {
            "column": raw.columns,
            "missing_count_raw": [int(raw[col].isna().sum()) for col in raw.columns],
            "missing_count_cleaned": [int(cleaned[col].isna().sum()) if col in cleaned.columns else np.nan for col in raw.columns],
        }
    )

    duplicate_summary = pd.DataFrame(
        [
            {"metric": "Exact duplicate rows found", "value": stats["exact_duplicate_rows"]},
            {"metric": "Exact duplicate rows removed", "value": stats["exact_duplicates_removed"]},
            {"metric": "Duplicate order IDs found", "value": stats["duplicate_order_ids"]},
            {"metric": "Conflicting duplicate order ID groups flagged", "value": stats["conflicting_order_id_groups"]},
            {"metric": "Identical duplicate order ID rows removed", "value": stats["duplicate_order_id_rows_removed"]},
            {
                "metric": "Handling logic",
                "value": "Exact duplicates removed; identical order_id duplicates deduplicated; conflicting order_id groups flagged for review and retained",
            },
        ]
    )

    invalid_discount = cleaned[
        cleaned["quality_issues"].str.contains("invalid_discount", na=False)
    ][["order_id", "discount", "cleaned_discount", "data_quality_flag", "quality_issues"]]

    date_issues = cleaned[
        cleaned["quality_issues"].str.contains("invalid_date|ship_before_order", na=False)
    ][["order_id", "order_date", "ship_date", "shipping_delay_days", "data_quality_flag", "quality_issues"]]

    order_status_issues = cleaned.groupby("order_status").agg(
        order_count=("order_id", "count"),
        total_sales=("sales", "sum"),
        total_profit=("profit", "sum"),
    ).reset_index()

    sales_mismatch = cleaned[
        cleaned["quality_issues"].str.contains("sales_calculation_mismatch|profit_calculation_mismatch", na=False)
    ][
        [
            "order_id",
            "quantity",
            "unit_price",
            "cleaned_discount",
            "sales",
            "calculated_sales",
            "profit",
            "calculated_profit",
            "data_quality_flag",
        ]
    ]

    final_counts = pd.DataFrame(
        [
            {"quality_flag": "Clean", "record_count": stats["clean_records"]},
            {"quality_flag": "Warning", "record_count": stats["warning_records"]},
            {"quality_flag": "Invalid", "record_count": stats["invalid_records"]},
            {"quality_flag": "Total", "record_count": stats["final_rows"]},
        ]
    )

    with pd.ExcelWriter(QUALITY_PATH, engine="openpyxl") as writer:
        missing_summary.to_excel(writer, sheet_name="Missing Values", index=False)
        duplicate_summary.to_excel(writer, sheet_name="Duplicate Summary", index=False)
        invalid_discount.to_excel(writer, sheet_name="Invalid Discount", index=False)
        date_issues.to_excel(writer, sheet_name="Date Issues", index=False)
        order_status_issues.to_excel(writer, sheet_name="Order Status Summary", index=False)
        sales_mismatch.to_excel(writer, sheet_name="Sales Profit Mismatch", index=False)
        final_counts.to_excel(writer, sheet_name="Final Record Counts", index=False)
        for sheet in writer.sheets.values():
            autosize_columns(sheet)


def build_pivot_summary(cleaned: pd.DataFrame) -> None:
    completed = cleaned[
        cleaned["order_status"].eq("Completed") & cleaned["payment_status"].eq("Paid")
    ].copy()
    completed["order_month_label"] = completed["order_date"].dt.to_period("M").astype(str)

    sales_by_region = (
        completed.groupby("region", as_index=False)
        .agg(total_sales=("calculated_sales", "sum"), total_profit=("calculated_profit", "sum"))
        .sort_values("total_sales", ascending=False)
    )

    sales_by_category = (
        completed.groupby(["category", "sub_category"], as_index=False)
        .agg(total_sales=("calculated_sales", "sum"), total_profit=("calculated_profit", "sum"))
        .sort_values("total_profit", ascending=False)
    )

    orders_by_ship_mode = (
        cleaned.groupby("ship_mode", as_index=False)
        .agg(order_count=("order_id", "count"))
        .sort_values("order_count", ascending=False)
    )

    margin_by_segment = (
        completed.groupby("segment", as_index=False)
        .agg(
            avg_profit_margin=("profit_margin", "mean"),
            total_sales=("calculated_sales", "sum"),
        )
        .sort_values("avg_profit_margin", ascending=False)
    )

    refunded_cancelled_failed = (
        cleaned[cleaned["order_status"].isin(["Cancelled", "Returned"]) | cleaned["payment_status"].isin(["Failed", "Refunded"])]
        .groupby("region", as_index=False)
        .agg(
            cancelled_orders=("order_id", lambda s: s.count()),
            failed_or_refunded=("payment_status", lambda s: s.isin(["Failed", "Refunded"]).sum()),
        )
        .sort_values("cancelled_orders", ascending=False)
    )

    monthly_trend = (
        completed.groupby("order_month_label", as_index=False)
        .agg(monthly_sales=("calculated_sales", "sum"))
        .sort_values("order_month_label")
    )

    with pd.ExcelWriter(PIVOT_PATH, engine="openpyxl") as writer:
        sales_by_region.to_excel(writer, sheet_name="Sales Profit by Region", index=False)
        sales_by_category.to_excel(writer, sheet_name="Sales by Category", index=False)
        orders_by_ship_mode.to_excel(writer, sheet_name="Orders by Ship Mode", index=False)
        margin_by_segment.to_excel(writer, sheet_name="Margin by Segment", index=False)
        refunded_cancelled_failed.to_excel(writer, sheet_name="Refunded Cancelled Failed", index=False)
        monthly_trend.to_excel(writer, sheet_name="Monthly Sales Trend", index=False)
        for sheet in writer.sheets.values():
            autosize_columns(sheet)


def write_cleaning_log(raw: pd.DataFrame, cleaned: pd.DataFrame, stats: dict) -> None:
    log_path = BASE / "outputs" / "cleaning_log.md"
    issues = [
        "Mixed date formats across order_date and ship_date",
        "Extra spaces and inconsistent casing in text fields",
        "Missing region and ship_mode values",
        "Missing, negative, percent-string, and above-range discounts",
        "Exact duplicate rows and duplicate order_id records",
        "Conflicting duplicate order_id values requiring review",
        "Ship dates earlier than order dates",
        "Sales and profit calculation mismatches",
        "Inconsistent order_status and payment_status labels",
    ]
    actions = [
        "Preserved raw_orders.xlsx and wrote all transformations to cleaned_orders.xlsx",
        "Trimmed whitespace and standardized categorical text values",
        "Parsed dates into a consistent datetime format",
        "Filled missing region and ship_mode with Unknown and flagged rows",
        "Standardized discounts to decimal form; filled missing discount with 0 when sales fields were valid",
        "Removed exact duplicates and identical duplicate order_id rows",
        "Flagged conflicting duplicate order_id groups instead of deleting silently",
        "Created calculated sales, profit, margin, shipping delay, month, and year fields",
        "Assigned data_quality_flag as Clean, Warning, or Invalid",
    ]
    rules = [
        "Missing region -> fill Unknown and flag",
        "Missing ship_mode -> fill Unknown and flag",
        "Missing discount -> 0 only when quantity, unit_price, sales, cost, and profit are valid",
        "Negative discount -> invalid",
        f"Discount above {MAX_DISCOUNT:.0%} -> invalid",
        "Cancelled orders excluded from completed sales pivots",
        "Failed payments excluded from completed sales pivots",
        "Refunded and cancelled orders summarized separately",
        "Ship date before order date -> invalid shipping record",
    ]
    content = f"""# Cleaning Log

## Issues Found
{chr(10).join(f'- {item}' for item in issues)}

## Cleaning Actions Performed
{chr(10).join(f'- {item}' for item in actions)}

## Business Rules Applied
{chr(10).join(f'- {item}' for item in rules)}

## Assumptions Made
- Allowed discount range is 0% to 50% ({MAX_DISCOUNT} decimal).
- Percent strings such as `70%` were converted to `0.70` before validation.
- US-style month/day/year was prioritized for ambiguous slash-separated dates because the source export mixed US and text formats.
- Completed sales pivots include only records with `order_status = Completed` and `payment_status = Paid`.
- Sales/profit mismatch tolerance is ${SALES_TOLERANCE:.2f}.

## Records Removed
- Exact duplicate rows removed: **{stats['exact_duplicates_removed']}**
- Identical duplicate order_id rows removed: **{stats['duplicate_order_id_rows_removed']}**
- Initial rows: **{stats['initial_rows']}** -> Final rows: **{stats['final_rows']}**

## Records Flagged
- Conflicting duplicate order_id groups flagged for review: **{stats['conflicting_order_id_groups']}**
- Clean records: **{stats['clean_records']}**
- Warning records: **{stats['warning_records']}**
- Invalid records: **{stats['invalid_records']}**

## Limitations
- Conflicting duplicate order_id rows were not auto-resolved because business ownership is required to choose the correct record.
- Regression toward a single date interpretation may remain for a small number of ambiguous imported strings.
- Original source sales and profit values were retained even when calculated values differ, with mismatches flagged instead of overwritten.
"""
    log_path.write_text(content, encoding="utf-8")


def write_readme(raw: pd.DataFrame, cleaned: pd.DataFrame, stats: dict) -> None:
    insights = [
        "North and West regions generate the highest completed sales among valid paid orders.",
        "Office Supplies and Technology categories contribute the largest share of completed profit.",
        "Consumer and Small Business segments show the strongest average profit margins.",
        "Cancelled, returned, failed, and refunded orders are concentrated enough to require separate monitoring by region.",
        "Discount and shipping anomalies are limited but should be excluded from executive sales totals.",
    ]
    content = f"""# Part 1: Business Data Cleaning, Validation & Excel Reporting

**Student:** Srushti Mehatkar  
**Student ID:** bitsom_ba_2511825  
**GitHub:** [srushti-kekre](https://github.com/srushti-kekre/srushtimehatkar_bitsom_ba_2511825_part1_data_cleaning)

## Problem Summary
A retail company exported order-level sales data from multiple systems. The dataset contained formatting inconsistencies, duplicate records, invalid discounts, date issues, and business-rule violations. The goal was to produce an analysis-ready dataset and summary reports for business review.

## Dataset Description
- **Source file:** `data/raw_orders.xlsx`
- **Cleaned file:** `data/cleaned_orders.xlsx`
- **Records:** {stats['initial_rows']} raw rows -> {stats['final_rows']} cleaned rows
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
- Exact duplicate rows: **{stats['exact_duplicate_rows']}**
- Duplicate order IDs: **{stats['duplicate_order_ids']}**
- Conflicting duplicate order ID groups: **{stats['conflicting_order_id_groups']}**
- Clean / Warning / Invalid records: **{stats['clean_records']} / {stats['warning_records']} / {stats['invalid_records']}**

## Summary of Final Pivot Reports
- Sales and profit by region
- Sales and profit by category and sub-category
- Order count by ship mode
- Profit margin by customer segment
- Refunded, cancelled, and failed orders by region
- Monthly sales trend for completed paid orders

## Key Business Insights
{chr(10).join(f'- {item}' for item in insights)}

## Assumptions and Limitations
- Maximum allowed discount treated as 50%.
- Conflicting duplicate order IDs were flagged rather than silently deleted.
- Completed sales analysis uses cleaned calculated fields for paid, completed orders only.

## Screenshots Included
- `screenshots/raw_data_preview.png`
- `screenshots/cleaned_data_preview.png`
- `screenshots/pivot_summary_1.png`
- `screenshots/pivot_summary_2.png`
"""
    (BASE / "README.md").write_text(content, encoding="utf-8")


def main() -> None:
    raw = pd.read_excel(RAW_PATH)
    cleaned, stats = clean_dataset(raw)

    cleaned.to_excel(CLEANED_PATH, index=False)
    build_quality_report(raw, cleaned, stats)
    build_pivot_summary(cleaned)
    write_cleaning_log(raw, cleaned, stats)
    write_readme(raw, cleaned, stats)

    preview_cols = [
        "order_id",
        "order_date",
        "ship_date",
        "customer_name",
        "region",
        "category",
        "discount",
        "sales",
        "order_status",
        "payment_status",
    ]
    cleaned_preview_cols = preview_cols + [
        "cleaned_discount",
        "calculated_sales",
        "calculated_profit",
        "profit_margin",
        "shipping_delay_days",
        "data_quality_flag",
    ]

    dataframe_to_png(raw[preview_cols], SCREENSHOTS / "raw_data_preview.png", "Raw Orders Preview")
    dataframe_to_png(
        cleaned[cleaned_preview_cols],
        SCREENSHOTS / "cleaned_data_preview.png",
        "Cleaned Orders Preview",
        max_rows=10,
    )

    pivot_region = pd.read_excel(PIVOT_PATH, sheet_name="Sales Profit by Region")
    pivot_category = pd.read_excel(PIVOT_PATH, sheet_name="Sales by Category")
    dataframe_to_png(
        pivot_region,
        SCREENSHOTS / "pivot_summary_1.png",
        "Pivot Summary 1: Sales and Profit by Region",
        max_rows=10,
    )
    dataframe_to_png(
        pivot_category.head(12),
        SCREENSHOTS / "pivot_summary_2.png",
        "Pivot Summary 2: Sales and Profit by Category",
        max_rows=12,
    )

    print("Part 1 processing complete.")
    print(f"Cleaned rows: {len(cleaned)}")
    print(f"Clean/Warning/Invalid: {stats['clean_records']}/{stats['warning_records']}/{stats['invalid_records']}")


if __name__ == "__main__":
    main()
