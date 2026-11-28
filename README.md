# Amazon India Sales Dashboard

**Student:** J kumar Gandharva  
**Tools used:** Python in VS Code, pandas, NumPy, Matplotlib, Seaborn, and openpyxl; a Jupyter notebook and Excel dashboard are supplied as companions

## 1. Project overview

This project helps Manoj present Amazon India order performance to Ravi, a manager who needs clear business information without technical detail. It combines overall performance, monthly trends, categories and products, order outcomes, payment methods, fulfillment methods, and states in one management dashboard.

The primary deliverable is [amazon_sales_analysis.py](amazon_sales_analysis.py), a Python program that can be opened and run in VS Code. It loads the source workbook, validates and prepares the data, calculates performance measures, and generates the analytical reports and dashboard exports. The Jupyter notebook provides a step-by-step companion with saved outputs and interactive filters. The Excel companion and dashboard image/PDF support the working-file and visual-export requirements in the supplied submission guide.

**Interpretation of sales:** Throughout this project, the main **Total Sales** KPI means the sum of the dataset's recorded order values across all statuses. It includes returned and cancelled orders, so it must not be described as collected cash or recognized accounting revenue. Separate delivered-only and active-order views make this distinction visible.

## 2. Dataset

| Item | Description |
|---|---|
| Original file | [Amazon_Sales_Data_India.xlsx](data/Amazon_Sales_Data_India.xlsx) |
| Size | 10,000 rows and 13 original columns |
| Order grain | 10,000 distinct order IDs; one row per order in this supplied file |
| Date range | 1 January 2024 to 30 August 2026 |
| Coverage | 5 categories, 25 product labels, 10 shipping states, 5 payment methods, and 3 fulfillment methods |
| Order statuses | Delivered, Shipped, Returned, and Cancelled |
| Original monetary fields | `Unit_Price_INR`, `Total_Sales_INR`, and `Profit_INR` |
| Other original fields | `Order_ID`, `Order_Date`, `Category`, `Product`, `Quantity`, `Discount_Pct`, `Payment_Method`, `Fulfillment`, `Order_Status`, and `Ship_State` |

The [project brief](docs/Project_Brief.pdf) requests four areas: overall sales/profit and monthly trends; category/product performance; order status and returns/cancellations; and payment, fulfillment, and state performance. The [requirements checklist](docs/Requirements_Checklist.md) maps all 25 requested elements to the delivered analysis and dashboard.

The original workbook is preserved byte for byte. Its SHA-256 checksum is:

```text
3a96bee1154336d797fbb78df4737a047c1827b1a13fb71798e71df63255a0f9
```

## 3. Data preparation

The Python analysis checks the source before calculating business metrics:

- No missing values were found in the 13 source columns.
- No exact duplicate rows or duplicate order IDs were found.
- All order dates could be parsed. The original workbook and its dates were preserved; analysis uses parsed dates in a separate DataFrame.
- Numeric types, quantities, prices, discounts, sales, and profit were inspected. The row calculation `Quantity × Unit_Price_INR × (1 − Discount_Pct)`, rounded to two decimal places, matches the supplied sales values.
- The 485 returned and 500 cancelled orders all have zero recorded profit. These rows remain in the all-order analysis. Their sales values are shown separately rather than treated as successful revenue.
- Derived information includes calendar months/years, status indicators, status-specific order values, grouped summaries, shares, rates, and comparable-period growth.
- The prepared analysis data is saved separately as [cleaned_amazon_sales.csv](data/cleaned_amazon_sales.csv). No values in the original workbook are overwritten.

**Treatment of returns, cancellations, and shipped orders:** The main totals reproduce the recorded source totals. An additional active-order value includes Delivered and Shipped rows; a delivered-only value includes Delivered rows. Returned and cancelled order values are excluded from those two views. No extra negative profit is invented for failed orders, because their recorded profit is already zero and a refund/cost ledger is not supplied. Shipped value and profit are retained as recorded pipeline amounts, without assuming that delivery or revenue recognition has occurred.

## 4. KPI definitions

Every calculation below uses the currently filtered rows. `N` is the number of distinct `Order_ID` values in that selection; because the supplied file contains one row per order, this also equals its row count. A ratio with a zero denominator is unavailable, rather than a meaningful zero performance rate.

| KPI | Definition |
|---|---|
| Total Sales / recorded order value | `SUM(Total_Sales_INR)` across all order statuses |
| Total Profit / recorded profit | `SUM(Profit_INR)` across all order statuses |
| Total Orders | `COUNT(DISTINCT Order_ID)` |
| Total Units Sold, as requested in the brief | `SUM(Quantity)` across all statuses; interpreted as **ordered units**, since failed and shipped orders are included |
| Average Order Value (AOV) | Total Sales ÷ Total Orders |
| Profit Margin % | `100 × Total Profit ÷ Total Sales`; an aggregate ratio, not an average of row percentages |
| Delivered Orders | Distinct orders with `Order_Status = Delivered` |
| Shipped Orders | Distinct orders with `Order_Status = Shipped` |
| Returned Orders | Distinct orders with `Order_Status = Returned` |
| Cancelled Orders | Distinct orders with `Order_Status = Cancelled` |
| Return Rate % | `100 × Returned Orders ÷ N` |
| Cancellation Rate % | `100 × Cancelled Orders ÷ N` |
| Combined returned/cancelled rate | `100 × (Returned Orders + Cancelled Orders) ÷ N` |
| Delivered order value | Sum of sales for Delivered rows only |
| Delivered profit and units | Sum of profit and quantity, respectively, for Delivered rows only |
| Active order value | Sum of sales for Delivered and Shipped rows |
| Returned/cancelled order value | Sum of sales for Returned and Cancelled rows; excluded from active value, not a measured net accounting loss |
| Returned/cancelled value share % | `100 × Returned/cancelled order value ÷ Total Sales` |
| Grouped sales, profit, units, orders | The same sums/counts grouped by month, category, product, payment method, fulfillment method, or state |
| Category return/cancellation rates | Status order count in the category ÷ all orders in that category × 100 |
| Sales/profit share % | A group's sales/profit ÷ the corresponding total in the selected population × 100 |
| Top 10 products | The 10 product labels with the largest summed recorded sales in the selection |
| Year-on-year growth % | `100 × (current comparable-period value ÷ previous comparable-period value − 1)` |
| Margin change | Current aggregate margin minus previous aggregate margin, in **percentage points** |

### Reconciled full-data totals

| Measure | Verified result |
|---|---:|
| Recorded order value / Total Sales | ₹155,789,893.89, or ₹15.58 crore |
| Recorded profit | ₹33,167,008.49, or ₹3.32 crore |
| Total orders | 10,000 |
| Ordered units | 24,926 |
| AOV | ₹15,578.99 |
| Aggregate profit margin | 21.29% |
| Delivered orders | 8,147 |
| Shipped orders | 868 |
| Returned orders | 485; return rate 4.85% |
| Cancelled orders | 500; cancellation rate 5.00% |
| Delivered order value | ₹125,894,209.85 |
| Delivered profit | ₹29,697,472.88 |
| Delivered units | 20,257 |
| Active order value: Delivered + Shipped | ₹140,141,151.25 |
| Returned + cancelled order value | ₹15,648,742.64, or 10.04% of recorded order value |

The status reconciliation is:

```text
Orders: 8,147 Delivered + 868 Shipped + 485 Returned + 500 Cancelled = 10,000
Value:  ₹125,894,209.85 + ₹14,246,941.40 + ₹7,960,583.45 + ₹7,688,159.19
        = ₹155,789,893.89
Profit: ₹29,697,472.88 + ₹3,469,535.61 + ₹0.00 + ₹0.00 = ₹33,167,008.49
```

One lakh is ₹100,000 and one crore is ₹10,000,000. Chart labels state their monetary unit; supporting CSV tables retain rupee values.

## 5. Dashboard preview

![Amazon India management dashboard](screenshots/dashboard.png)

Open [amazon_sales_analysis.py](amazon_sales_analysis.py) in VS Code to inspect or run the code. The [dashboard PDF](screenshots/dashboard.pdf) provides a scalable visual export, the [Excel dashboard](dashboard/Amazon_India_Dashboard.xlsx) provides workbook interaction, and the [executed Jupyter notebook](notebooks/Amazon_India_Sales_Analysis.ipynb) presents the analysis step by step. The saved PNG/PDF show the default selection covering all source data; they are static exports.

## 6. Key findings

These five findings use the complete supplied dataset unless a comparison period is specified. The Python program calculates the results; evidence is also available in the executed notebook and [supporting tables](reports/tables/).

1. **Sales and profit both increased over comparable months.** January–July 2026 recorded sales were **₹36,286,423.13**, compared with **₹33,634,174.67** in January–July 2025: an increase of **7.89%**. Profit increased from **₹7,064,054.63** to **₹7,748,752.33**, or **9.69%**, and aggregate margin improved from **21.00% to 21.35%**, a **0.35 percentage-point** gain. The latest August observation ends on 30 August, so August is excluded from this full-month comparison.

2. **The recorded value is concentrated in Electronics & Mobiles.** This category contributes **₹123,569,507.07**, or **79.32% of sales**, and **₹26,310,257.24**, or **79.33% of profit**, from **30.45% of orders**. The top product label is **Laptop Backpack**, with **₹26,529,187.41** of recorded sales and **17.03%** of the total. This concentration matters for planning, but the unusually broad product price ranges require catalog validation before assuming these labels represent comparable real-world SKUs.

3. **Returned and cancelled orders materially change the revenue picture.** There are **985** such orders, or **9.85% of all orders**, representing **₹15,648,742.64** and **10.04% of recorded order value**. Electronics & Mobiles accounts for **₹12,423,842.80**, or **79.39%**, of this excluded value. These amounts identify recorded value attached to unsuccessful outcomes; they are not an audited estimate of net financial loss.

4. **UPI and Amazon fulfillment carry most of the recorded business.** UPI contributes **50.40% of sales** and **50.21% of profit**. Amazon (FBA) contributes **69.02% of sales** and **68.99% of profit**. Seller Flex has a **6.31% cancellation rate**, compared with **4.55%** for Amazon (FBA). The difference is a descriptive signal for investigation; this dataset does not establish that the fulfillment method caused cancellations.

5. **Three states account for almost half of recorded sales.** Maharashtra, Karnataka, and Delhi together contribute **49.00%**. Maharashtra leads with **₹29,554,237.21** of sales, **₹6,301,731.56** of profit, and **1,840 orders**. These are sizable markets to monitor for availability and service quality, while recognizing that absolute totals do not measure market penetration or untapped demand.

## 7. Recommendations

1. **Prioritize an Electronics & Mobiles returns/cancellations review.** Investigate the causes behind its **₹1.24 crore** of returned/cancelled order value before expanding promotions. Review product-level outcomes, order handling, and customer feedback; establish a measured improvement pilot. The dataset identifies where to investigate but does not contain reasons that justify assuming a specific cause.

2. **Protect the high-volume channels and markets, and investigate fulfillment differences.** Use the UPI/FBA concentration and the three leading states to prioritize operational monitoring and availability. Compare Seller Flex and FBA cancellation rates within the same category, state, and period before changing fulfillment allocations; the observed **6.31% versus 4.55%** rates may reflect different order mixes.

3. **Validate catalog values and monitor growth on a consistent basis.** Confirm product identifiers and unit prices before using the product ranking for inventory or investment decisions. Review recorded, delivered, and active values together, and compare complete, equivalent periods. Track whether the January–July sales growth of **7.89%** continues while protecting the observed margin improvement.

## 8. How to use the dashboard

### Run the Python code in VS Code

1. Extract the complete project folder and keep its relative structure.
2. In VS Code, choose **File → Open Folder** and open `amazon-india-sales-dashboard`, the folder containing `amazon_sales_analysis.py` and `requirements.txt`.
3. Use **Python 3.11 or newer** (the project was tested with Python 3.12). Install the **Python extension** for VS Code if it is not already available, and open **Terminal → New Terminal** in that project folder.
4. Create an environment, install the dependencies, and run the program using the commands below.

**Windows terminal:**

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe amazon_sales_analysis.py
```

These commands use the environment's Python executable directly, so activating an environment or changing PowerShell execution policy is unnecessary.

**macOS/Linux terminal:**

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python amazon_sales_analysis.py
```

In VS Code, use **Python: Select Interpreter** to select this project's `.venv` interpreter. Once the correct environment is selected and available to the terminal, the basic command is:

```bash
python amazon_sales_analysis.py
```

The default run processes all source data and writes the analysis outputs into `reports/` and dashboard exports into `screenshots/`. It preserves the original workbook. The supplied `.vscode/launch.json` also allows debugging the script with the selected interpreter and the project folder as the working directory.

### Filter the Python analysis

The program accepts optional command-line filters:

| Argument | Example | Purpose |
|---|---|---|
| `--start-date` | `2026-01-01` | Beginning of the selected date interval |
| `--end-date` | `2026-07-31` | End of the selected date interval |
| `--category` | `"Electronics & Mobiles"` | Keep one category |
| `--state` | `Maharashtra` | Keep one shipping state |
| `--payment` | `UPI` | Keep one payment method |
| `--fulfillment` | `"Amazon (FBA)"` | Keep one fulfillment method |

Example in the Windows VS Code terminal:

```powershell
.\.venv\Scripts\python.exe amazon_sales_analysis.py --start-date 2026-01-01 --end-date 2026-07-31 --category "Electronics & Mobiles" --state Maharashtra --payment UPI --fulfillment "Amazon (FBA)"
```

Omit an argument to include all values for that dimension. Filtered runs write to **`reports/filtered/`** and **`screenshots/filtered/`**, preserving the default full-data reports and dashboard exports. Running the command without filters rebuilds the full-data outputs.

### Optional: use the notebook in VS Code

The main program does not require Jupyter. To use the step-by-step notebook, install the additional dependencies:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-notebook.txt
```

On macOS/Linux, use `.venv/bin/python` in place of the Windows executable. Install VS Code's **Jupyter extension**, open `notebooks/Amazon_India_Sales_Analysis.ipynb`, select the project's `.venv` Python kernel, and choose **Run All**. The notebook can also be opened in JupyterLab after these extra dependencies are installed. Saved outputs are readable without re-execution.

**Notebook filters:** Start date, end date, `Category`, `Ship_State`, `Payment_Method`, and `Fulfillment`. Changing a selection recomputes the dashboard from the filtered data. Use all values and the full date interval to restore the full-data view. Widget interaction requires a running Python kernel; a static GitHub notebook preview cannot execute filters.

**Excel filters:** Open `dashboard/Amazon_India_Dashboard.xlsx` and use its Category, State, and Year dropdowns. KPI formulas and dashboard summaries recalculate for the selected combination. Keep spreadsheet calculation enabled when using the workbook.

The Excel controls are `Dashboard!B6` (Category), `Dashboard!P6` (State), and `Dashboard!AD6` (Year). All default to **All**. Formulas, filter changes, chart references and exported values were checked with the spreadsheet calculation engine; desktop Excel was not available for an application-level check. The Excel companion uses bounded ranges for these 10,000 supplied records. It does not automatically import appended source rows; a different dataset requires refreshing the Data sheet and extending the ranges. The Python analysis reads the supplied source file on each run.

### Project files

```text
README.md
amazon_sales_analysis.py
requirements.txt
requirements-notebook.txt
.vscode/launch.json
notebooks/Amazon_India_Sales_Analysis.ipynb
dashboard/Amazon_India_Dashboard.xlsx
data/Amazon_Sales_Data_India.xlsx
data/cleaned_amazon_sales.csv
screenshots/dashboard.png
screenshots/dashboard.pdf
reports/Analysis_Summary.md
reports/tables/*.csv
docs/Project_Brief.pdf
docs/Submission_Guidelines.pdf
docs/Requirements_Checklist.md
```

### Submit on GitHub

The project repository has been created at **[harshithchowdharymusunuru-boop/amazon-india-sales-dashboard](https://github.com/harshithchowdharymusunuru-boop/amazon-india-sales-dashboard)**. GitHub displays its visibility as **Public**.

The [submission guide](docs/Submission_Guidelines.pdf) requires the repository's **main URL**. Upload the complete project contents while retaining the folder structure, check the uploaded files, and verify that the main page opens without signing in. Do not upload the local `.venv` environment. Submit the repository's main URL on the LMS, rather than the ZIP, a single file, or a cloud-drive link.

**Current status:** repository creation and its Public visibility setting are complete. Uploading the full project, checking the uploaded files, independently confirming access without signing in, and LMS submission remain pending. The guide also asks for meaningful commits as work progresses; do not fabricate development history or mark that requirement complete without actual commits. The working `.xlsx` companion is included alongside the primary `.py` code and companion `.ipynb` to address the guide's Excel/Power BI working-file requirement.

## 9. Limitations

- The data describes the supplied order sample, not verified company-wide Amazon India financial results. There is no external source establishing its completeness or representativeness.
- All-status sales are recorded order value. Profit is the amount supplied in `Profit_INR`; no cost breakdown, cash ledger, tax treatment, refund settlement, or audited revenue-recognition policy is available.
- Status is a snapshot. Shipped orders may later be delivered, returned, or cancelled. Return/cancellation rates use all selected orders as the denominator and are not mature-cohort rates.
- Dates run through **30 August 2026**. Comparisons avoid treating 2026 as a complete year or August as a complete calendar month.
- Product labels have broad unit-price variation and lack SKU-level detail or an independent catalog. Values are flagged for review rather than silently corrected or removed.
- No customer IDs, return reasons, cancellation reasons, delivery times, marketing spend, inventory balances, or market-size data are provided. This prevents customer retention, causal, service-time, marketing ROI, or market-penetration conclusions.
- The static screenshot/PDF display the default full-data view. Generate a different view with the Python command-line filters, use a running notebook kernel for widgets, or use a spreadsheet application that recalculates the workbook.

The conclusions are descriptive and traceable to the supplied data. Proposed business actions are investigation and monitoring priorities, not claims of proven causes or guaranteed financial benefits.
