# Requirements Coverage and Submission Checklist

This checklist maps the supplied [dashboard brief](Project_Brief.pdf) and [submission guidelines](Submission_Guidelines.pdf) to the project deliverables. The primary analytical implementation is a Python script that can be opened and run in VS Code, following the user's clarified preference. The notebook is a step-by-step companion, and the Excel companion addresses the guide's working dashboard format.

**Primary Python code:** [amazon_sales_analysis.py](../amazon_sales_analysis.py)  
**Companion notebook:** [Amazon_India_Sales_Analysis.ipynb](../notebooks/Amazon_India_Sales_Analysis.ipynb)  
**Working Excel dashboard:** [Amazon_India_Dashboard.xlsx](../dashboard/Amazon_India_Dashboard.xlsx)  
**Full dashboard exports:** [PNG](../screenshots/dashboard.png) and [PDF](../screenshots/dashboard.pdf)

Section labels below describe the corresponding Python/notebook analysis topic, rather than relying on line or cell numbers. The consolidated management dashboard brings the four business areas together; the script, notebook, and CSV exports supply supporting detail.

## 1. All 25 business requirements

| # | Requirement | Source page | Python / companion notebook topic | Dashboard and export coverage |
|---:|---|---|---|---|
| 1 | Total Sales | Brief p. 2 | Overall Sales and Profit Performance / KPI definitions | Recorded order value KPI; Excel and consolidated PNG/PDF |
| 2 | Total Profit | Brief p. 2 | Overall Sales and Profit Performance / KPI definitions | Recorded profit KPI; Excel and consolidated PNG/PDF |
| 3 | Total Orders | Brief p. 2 | Overall Sales and Profit Performance / KPI definitions | Distinct order count KPI; Excel and consolidated PNG/PDF |
| 4 | Total Units Sold | Brief p. 2 | Overall Sales and Profit Performance / KPI definitions | Ordered-units KPI, with delivered units distinguished in the analysis |
| 5 | Average Order Value | Brief p. 2 | Overall Sales and Profit Performance / KPI definitions | AOV KPI = recorded sales ÷ orders |
| 6 | Profit Margin % | Brief p. 2 | Overall Sales and Profit Performance / KPI definitions | Aggregate margin KPI = recorded profit ÷ recorded sales × 100 |
| 7 | Monthly Sales & Profit Trend | Brief p. 2 | Monthly Sales and Profit Trend | Chronological monthly sales/profit visual |
| 8 | Category-wise Sales | Brief p. 3 | Category and Product Performance | Category sales comparison and supporting table |
| 9 | Category-wise Profit | Brief p. 3 | Category and Product Performance | Category profit comparison/table |
| 10 | Category-wise Units Sold | Brief p. 3 | Category and Product Performance | Category ordered-units comparison/table |
| 11 | Top 10 Products by Sales | Brief p. 3 | Category and Product Performance | Descending top-10 product ranking |
| 12 | Delivered Orders | Brief p. 4 | Order Status and Revenue Exposure | Delivered count in order-status view |
| 13 | Shipped Orders | Brief p. 4 | Order Status and Revenue Exposure | Shipped count in order-status view |
| 14 | Returned Orders | Brief p. 4 | Order Status and Revenue Exposure | Returned count in order-status view |
| 15 | Cancelled Orders | Brief p. 4 | Order Status and Revenue Exposure | Cancelled count in order-status view |
| 16 | Return Rate % | Brief p. 4 | Order Status and Revenue Exposure | Returned orders ÷ all selected orders × 100 |
| 17 | Cancellation Rate % | Brief p. 4 | Order Status and Revenue Exposure | Cancelled orders ÷ all selected orders × 100 |
| 18 | Category-wise Returns & Cancellations | Brief p. 4 | Order Status and Revenue Exposure | Category comparison with separate returned/cancelled counts |
| 19 | Sales by Payment Method | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Payment-method sales comparison/table |
| 20 | Profit by Payment Method | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Payment-method profit comparison/table |
| 21 | Sales by Fulfillment Method | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Fulfillment sales comparison/table |
| 22 | Profit by Fulfillment Method | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Fulfillment profit comparison/table |
| 23 | State-wise Sales | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Shipping-state sales comparison |
| 24 | State-wise Profit | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Shipping-state profit table/comparison |
| 25 | State-wise Orders | Brief p. 5 | Payment, Fulfillment and Geographic Performance | Shipping-state order counts |

**Metric scope:** The main sales/profit measures reproduce all-status recorded values. Ordered units are explicitly distinguished from delivered units. The order-status analysis separately reports delivered value, shipped value, and returned/cancelled value, with the denominator of every rate stated. Returned/cancelled order value is not presented as an audited net loss. See the [README KPI definitions](../README.md#4-kpi-definitions).

## 2. Data preparation and validation requirements

| Guide requirement | Implementation/evidence |
|---|---|
| Preserve the original dataset | `data/Amazon_Sales_Data_India.xlsx` is an unchanged copy of the upload; SHA-256 is documented in README and analysis |
| Preserve original dates | Original file is untouched; parsed dates are used separately; observed coverage remains 2024-01-01 to 2026-08-30 |
| Check missing values | All 13 source fields checked; no missing values found |
| Check duplicate rows and orders | No exact duplicate rows or duplicate `Order_ID` values found |
| Inspect data types and calculations | Dates and numeric fields validated; rounded quantity-price-discount calculation reconciles to source sales |
| Document derived fields | Date/month/year information, status indicators, status values, grouped summaries, shares, rates, and growth are explained in the notebook |
| Explain cancelled/returned treatment | All-status totals plus active and delivered-only views; failed orders already have zero recorded profit |
| Keep cleaned data separate | `data/cleaned_amazon_sales.csv`; original workbook remains unchanged |
| Reconcile KPIs | Source totals agree with grouped/status totals; 10,000 orders, ₹155,789,893.89 recorded sales, ₹33,167,008.49 recorded profit, and 24,926 ordered units |
| Use fair time comparisons | January–July 2026 is compared with January–July 2025; partial August 2026 is identified |
| Explain possible data limitations | Broad product prices, snapshot status, absent SKU/customer/cost/refund information, and sample coverage are documented |

## 3. Dashboard and documentation requirements

| Guide requirement | Project evidence |
|---|---|
| Primary code in VS Code | Root `amazon_sales_analysis.py`; run with the Python extension/interpreter and the project folder open |
| Working dashboard file | `dashboard/Amazon_India_Dashboard.xlsx`, accompanied by the primary Python script and step-by-step Jupyter notebook |
| Clear whole-dashboard screenshot | `screenshots/dashboard.png` |
| Dashboard PDF | `screenshots/dashboard.pdf` |
| Data-linked KPIs and filters | Python command-line filters and notebook controls use the selected DataFrame; workbook dropdowns drive recalculated KPI formulas and summaries |
| Python command-line controls | `--start-date`, `--end-date`, `--category`, `--state`, `--payment`, and `--fulfillment` |
| Preserve default outputs after filtering | Filtered reports go to `reports/filtered/`; filtered PNG/PDF exports go to `screenshots/filtered/` |
| Notebook filter controls | Start/end date, Category, Ship_State, Payment_Method, and Fulfillment; a running kernel is required |
| Excel filter controls | Category, State, and Year dropdowns |
| Readable units and labels | Rupee amounts with stated rupee/lakh/crore units, readable category/state labels, percentages, and order/unit counts |
| Every brief section on the dashboard | Consolidated management view covers overall/monthly, category/product, status, and payment/fulfillment/state sections |
| README overview and dataset | README sections 1–2 |
| README preparation and KPI formulas | README sections 3–4 |
| README dashboard preview | README section 5 |
| 3–5 quantified findings | Five findings in README section 6, supported by notebook results and CSV tables |
| 2–3 actionable recommendations | Three evidence-linked recommendations in README section 7 |
| Usage instructions | README section 8 covers opening the project folder in VS Code, Windows commands without activation, macOS/Linux commands, filters, optional notebook execution, and submission steps |
| Limitations | README section 9 |
| No template placeholders | Actual student name, tools, dataset details, calculations, findings, and recommendations supplied |
| Reproducible dependencies and outputs | Basic dependencies in `requirements.txt`; optional Jupyter dependencies in `requirements-notebook.txt`; primary script, executed notebook, original data, cleaned CSV, and `reports/tables/` |
| VS Code debugging setup | `.vscode/launch.json` uses the selected interpreter and project folder as its working directory |
| Preserve the supplied brief and guide | `docs/Project_Brief.pdf` and `docs/Submission_Guidelines.pdf` |

The PNG and PDF retain the default full-data view. Run `python amazon_sales_analysis.py` in the configured project environment to reproduce the analysis, or supply command-line filters for a selected view. Notebook widgets require a running kernel; a static GitHub notebook preview does not run ipywidgets.

## 4. GitHub and LMS submission status

Repository: **[harshithchowdharymusunuru-boop/amazon-india-sales-dashboard](https://github.com/harshithchowdharymusunuru-boop/amazon-india-sales-dashboard)**. The repository is **Public** and contains all **32 project files**. Uploaded contents matched the publication manifest, access without signing in was confirmed, and the GitHub notebook preview rendered the tables and five saved chart images. The repository contains multiple meaningful actual commits. LMS submission has not been performed.

- [x] Create the correct GitHub repository.
- [x] Confirm that the repository visibility setting is **Public**.
- [x] Upload/commit the complete project contents while preserving the documented folder structure.
- [x] Verify all 32 uploaded files against the publication manifest, with no missing, extra, or mismatched files.
- [x] Open the main repository URL without signing in and confirm public access.
- [x] Record the project in multiple meaningful actual commits.
- [ ] Read and understand the Python analysis and companion notebook's calculations, findings, and recommendations before presenting the work.
- [ ] Submit the repository's **main URL** on the LMS.

The guide accepts the repository link, not a ZIP, a single-file URL, or a OneDrive/Google Drive link. GitHub publication and verification are complete; the learner's LMS submission remains pending.

## 5. Marking areas addressed

| Area | Guide marks | Evidence to review |
|---|---:|---|
| Project Flow & Structure | 10 | Organized project, runnable Python script, companion notebook sequence, README, and this mapping |
| Technical Implementation | 20 | All 25 requested elements, reproducible calculations, and working dashboards |
| Data Cleaning & Preprocessing | 10 | Explicit checks, unchanged dates/source, prepared-data copy, and status treatment |
| Dashboard Design & Visualization | 20 | Consolidated dashboard, labels/units, PNG/PDF exports, and filter controls |
| Findings & Insights | 15 | Quantified findings covering trends, categories/products, status, payment, fulfillment, and geography |
| Interpretation & Conclusion | 25 | Specific recommendations, business meaning, and clear limits on conclusions |

This is a coverage checklist, not an awarded grade. The evaluator determines the final score.
