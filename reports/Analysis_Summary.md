# Amazon India sales analysis

## Scope and headline results

Source: `Amazon_Sales_Data_India.xlsx`, worksheet `Sheet1`, 10,000 source rows and 13 source columns. Source coverage: 2024-01-01 to 2026-08-30. This report uses: **All orders; all dates and dimensions**.

| Metric | Result |
| --- | --- |
| Recorded order sales | ₹155,789,893.89 |
| Source profit | ₹33,167,008.49 |
| Distinct orders | 10,000 |
| Units ordered | 24,926 |
| Average recorded order value | ₹15,578.99 |
| Source profit margin | 21.29% |
| Return rate | 4.85% |
| Cancellation rate | 5.00% |

## Status reconciliation

| Order_Status | Orders | Units | Sales_INR | Profit_INR |
| --- | --- | --- | --- | --- |
| Delivered | 8147 | 20257 | ₹125,894,209.85 | ₹29,697,472.88 |
| Shipped | 868 | 2179 | ₹14,246,941.40 | ₹3,469,535.61 |
| Returned | 485 | 1226 | ₹7,960,583.45 | ₹0.00 |
| Cancelled | 500 | 1264 | ₹7,688,159.19 | ₹0.00 |

Recorded sales include all four statuses. Active order value (Delivered + Shipped) is **₹14.01 Cr**. Delivered-only order value is **₹12.59 Cr**. Returned/cancelled order value is **₹1.56 Cr**. Shipped orders remain pipeline. These are operational order-value views, not independently verified recognized revenue or cash collections.

The brief's units KPI is reported as **units ordered**, because the source includes returned/cancelled quantities. Delivered units are **20,257**; active units are **22,436**. Both are also displayed in the dashboard.

## Five findings

1. Jan–Jul 2026 versus the same months in 2025: recorded sales changed by +7.89% and source profit by +9.69%. Margin changed by +0.35 percentage points. Partial final months are excluded.

2. Electronics & Mobiles contributes 79.32% of recorded sales from 30.45% of orders. The highest-sales product is Laptop Backpack at ₹2.65 Cr.

3. Returns and cancellations affect 985 orders and ₹1.56 Cr of recorded order value (10.04% of sales). Electronics & Mobiles contributes 79.39% of that value. This is associated order value, not a measured accounting loss.

4. UPI contributes 50.40% of recorded sales; Amazon (FBA) contributes 69.02%. Channel contributions reflect the observed mix and do not establish causation.

5. Maharashtra leads recorded sales at ₹2.96 Cr. Maharashtra, Karnataka, Delhi together contribute 49.00% of recorded sales.

## Three recommended actions

1. Investigate Electronics & Mobiles returns and cancellations first: ₹1.24 Cr in associated order value. Collect failure reasons and validate product prices before changing stock or pricing. These data identify a review priority, not a recoverable-sales promise.

2. Seller Flex's cancellation rate is 6.31%, versus 4.55% for FBA. Check inventory availability, delivery promises, and cancellation reasons in comparable groups before changing fulfilment allocation.

3. Protect checkout and availability in the largest segments: UPI and Maharashtra, Karnataka, Delhi. Use the filters to locate specific product or fulfilment issues, and measure whether subsequent changes improve outcomes.

## Calculation definitions

- Recorded sales = sum of `Total_Sales_INR` for every selected order.
- Source profit = sum of `Profit_INR` for the same selected orders. This is already zero for all returned/cancelled orders in the supplied file.
- Orders = number of distinct `Order_ID` values. The supplied file has exactly one row per order.
- Units ordered = sum of `Quantity`; delivered units and active units use their named status scopes.
- Average order value = recorded sales / all selected distinct orders.
- Profit margin = total source profit / total recorded sales × 100; it is not the mean of row margins.
- Return rate = distinct Returned orders / all selected distinct orders × 100.
- Cancellation rate = distinct Cancelled orders / all selected distinct orders × 100.
- Category-specific status rates use the orders within that category as the denominator.
- Active value = sum of recorded sales for Delivered and Shipped orders. Excluded value = Returned + Cancelled recorded value.
- Empty denominators are unavailable. Money is aggregated in integer paise and displayed as rupees, lakh (100,000 rupees), or crore (10,000,000 rupees).

## Data preparation and validation

All source rows are retained. The original workbook and its date text are unchanged. A separate working copy parses dates, normalizes surrounding whitespace, and adds calendar, integer-paise and status fields. This source required 0 whitespace changes. Validation covers missing cells, duplicate rows/order IDs, date and numeric parsing, quantity/discount ranges, the discounted-sales formula, exact Decimal sums, grouped reconciliations, source-file hash preservation, and changed filter selections. See `data_quality.csv` and `validation_checks.csv` beside this report.

## Limits on interpretation

The analysis describes only the supplied workbook; its provenance does not establish actual Amazon company performance. Profit cannot be independently recomputed without costs. There are no customer identifiers, refund or settlement cash flows, return/cancellation reasons, delivery dates, or status-change dates. Rates are status snapshots grouped by order date, not time-to-return or event-month rates. The source ends on 30 August 2026, so the final month is partial. Comparable growth uses the same complete months in both years. Payment/fulfilment differences are descriptive and may reflect category/state mix. Product prices span unusually wide ranges; values are preserved pending source-owner verification. Low sales alone do not prove poor product performance because inventory, exposure, and targets are unavailable.

## Reproducibility

Run `python amazon_sales_analysis.py` from the project root. Filters are documented by `python amazon_sales_analysis.py --help`. Full-data exports and filtered exports have separate folders. The companion notebook runs the same Python functions step by step.

Original source SHA-256: `3a96bee1154336d797fbb78df4737a047c1827b1a13fb71798e71df63255a0f9`.

The supplied requirements are in `docs/Project_Brief.pdf` (pages 2–5) and `docs/Submission_Guidelines.pdf` (pages 1–7). `docs/Requirements_Checklist.md` maps the implementation to all 25 business requirements.
