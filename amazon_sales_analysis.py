"""Amazon India sales analysis for VS Code.

Run from the project folder: python amazon_sales_analysis.py
Use --help for filters. All calculations use the supplied workbook.
The # %% markers also support VS Code's Python Interactive window.
"""

# %% Imports and settings
from __future__ import annotations

import argparse
import hashlib
import json
import textwrap
from decimal import Decimal
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
from matplotlib.ticker import MaxNLocator
import numpy as np
import pandas as pd
import seaborn as sns

PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_DATA = PROJECT_DIR / "data" / "Amazon_Sales_Data_India.xlsx"
STATUSES = ["Delivered", "Shipped", "Returned", "Cancelled"]
REQUIRED_COLUMNS = [
    "Order_ID", "Order_Date", "Category", "Product", "Quantity",
    "Unit_Price_INR", "Discount_Pct", "Total_Sales_INR", "Profit_INR",
    "Payment_Method", "Fulfillment", "Order_Status", "Ship_State",
]
DIMENSIONS = ["Category", "Product", "Payment_Method", "Fulfillment", "Ship_State"]
COLORS = {
    "navy": "#172B4D", "blue": "#2878B5", "teal": "#008C82",
    "amber": "#DE9A28", "red": "#C84D54", "muted": "#56677C",
    "paper": "#F1F5FA", "grid": "#DCE5EF",
}
sns.set_theme(style="whitegrid", palette=[COLORS["blue"], COLORS["teal"]])
plt.rcParams.update({
    "font.family": "DejaVu Sans", "axes.titleweight": "bold",
    "axes.labelcolor": COLORS["muted"], "text.color": COLORS["navy"],
    "axes.edgecolor": COLORS["grid"], "grid.alpha": 0.45,
    "figure.dpi": 100, "savefig.facecolor": COLORS["paper"],
    "pdf.fonttype": 42, "ps.fonttype": 42,
})

DATA_DICTIONARY = {
    "Order_ID": "Unique order identifier; one row per order in this file.",
    "Order_Date": "Original order-date text in YYYY-MM-DD format; preserved.",
    "Category": "Product category supplied in the source.",
    "Product": "Product name supplied in the source.",
    "Quantity": "Units ordered on the order, including unsuccessful statuses.",
    "Unit_Price_INR": "Recorded price per unit, in Indian rupees.",
    "Discount_Pct": "Discount as a fraction: 0.25 means 25%.",
    "Total_Sales_INR": "Discounted recorded order value, including all statuses.",
    "Profit_INR": "Source profit; no independent cost breakdown is provided.",
    "Payment_Method": "Recorded payment method, not proof of collection.",
    "Fulfillment": "Amazon (FBA), Merchant (FBM), or Seller Flex.",
    "Order_Status": "Delivered, Shipped, Returned, or Cancelled snapshot status.",
    "Ship_State": "Shipping state/territory label provided in the workbook.",
}


def ratio(numerator: float, denominator: float) -> float:
    """Return NaN, rather than a misleading zero, for an empty denominator."""
    return float(numerator / denominator) if denominator else float("nan")


def money(value: float, unit: str = "Cr") -> str:
    scale = {"Cr": 10_000_000, "L": 100_000, "INR": 1}[unit]
    if not np.isfinite(value):
        return "n/a"
    suffix = "" if unit == "INR" else f" {unit}"
    return f"₹{value / scale:,.2f}{suffix}"


def percent(value: float) -> str:
    return f"{value:.2f}%" if np.isfinite(value) else "n/a"


def markdown_table(frame: pd.DataFrame) -> str:
    """Write a small Markdown table without an optional tabulate dependency."""
    def clean(value):
        return str(value).replace("|", "/").replace("\n", " ")
    header = "| " + " | ".join(map(clean, frame.columns)) + " |"
    rule = "| " + " | ".join(["---"] * len(frame.columns)) + " |"
    rows = ["| " + " | ".join(map(clean, row)) + " |"
            for row in frame.itertuples(index=False, name=None)]
    return "\n".join([header, rule, *rows])


# %% Load and validate the original data, then create a separate working copy
def load_and_prepare(data_path: str | Path = DEFAULT_DATA):
    path = Path(data_path).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(
            f"Dataset not found: {path}\nExtract the complete project folder, "
            "or supply --data followed by the Excel file path."
        )
    source_hash = hashlib.sha256(path.read_bytes()).hexdigest()
    raw = pd.read_excel(path, sheet_name="Sheet1", engine="openpyxl")
    missing_columns = sorted(set(REQUIRED_COLUMNS) - set(raw.columns))
    if missing_columns:
        raise ValueError(f"Required source columns are missing: {missing_columns}")

    # The raw DataFrame and the original workbook remain unchanged.
    data = raw.copy(deep=True)
    text_columns = data.select_dtypes(include="object").columns
    whitespace_changes = 0
    for column in text_columns:
        if column == "Order_Date":
            continue  # Keep the original date text exactly as received.
        stripped = data[column].astype("string").str.strip()
        whitespace_changes += int((stripped != data[column]).fillna(False).sum())
        data[column] = stripped

    data["Order_Date_Parsed"] = pd.to_datetime(
        data["Order_Date"], format="%Y-%m-%d", errors="coerce"
    )
    numeric_columns = ["Quantity", "Unit_Price_INR", "Discount_Pct",
                       "Total_Sales_INR", "Profit_INR"]
    for column in numeric_columns:
        data[column] = pd.to_numeric(data[column], errors="coerce")

    expected_sales = np.round(
        data["Quantity"] * data["Unit_Price_INR"] * (1 - data["Discount_Pct"]), 2
    )
    blank_strings = sum(int(raw[c].astype("string").str.strip().eq("").sum())
                        for c in raw.select_dtypes(include="object").columns)
    checks = [
        ("Missing source cells", int(raw.isna().sum().sum()) == 0,
         str(int(raw.isna().sum().sum()))),
        ("Blank text values", blank_strings == 0, str(blank_strings)),
        ("Exact duplicate rows", not raw.duplicated().any(), str(int(raw.duplicated().sum()))),
        ("Duplicate order IDs", not data["Order_ID"].duplicated().any(),
         str(int(data["Order_ID"].duplicated().sum()))),
        ("Date parsing", data["Order_Date_Parsed"].notna().all(),
         f"{int(data['Order_Date_Parsed'].isna().sum())} invalid dates"),
        ("Numeric parsing", data[numeric_columns].notna().all().all(),
         f"{int(data[numeric_columns].isna().sum().sum())} invalid numeric values"),
        ("Positive whole quantities", ((data["Quantity"] > 0) &
         (data["Quantity"] % 1 == 0)).all(), "Quantity > 0 and integer"),
        ("Positive unit prices", data["Unit_Price_INR"].gt(0).all(), "Unit price > 0"),
        ("Discount range", data["Discount_Pct"].between(0, 1).all(), "0 <= discount <= 1"),
        ("Known status labels", data["Order_Status"].isin(STATUSES).all(),
         ", ".join(sorted(data["Order_Status"].dropna().unique()))),
        ("Sales calculation", np.isclose(data["Total_Sales_INR"], expected_sales,
         atol=0.001, rtol=0).all(), "Round(quantity × price × (1 - discount), 2)"),
        ("Original date text preserved", data["Order_Date"].equals(raw["Order_Date"]),
         "Original order and source date column unchanged"),
    ]
    quality = pd.DataFrame(checks, columns=["Check", "Passed", "Detail"])
    failures = quality.loc[~quality["Passed"], "Check"].tolist()
    if failures:
        raise ValueError("Source validation failed; inspect these issues: " + ", ".join(failures))

    data["Quantity"] = data["Quantity"].astype("int64")
    data["Month_Start"] = data["Order_Date_Parsed"].dt.to_period("M").dt.to_timestamp()
    data["Month"] = data["Order_Date_Parsed"].dt.strftime("%Y-%m")
    data["Year"] = data["Order_Date_Parsed"].dt.year
    # Use integer paise for exact aggregation of the two-decimal money fields.
    data["Sales_Paise"] = np.rint(data["Total_Sales_INR"] * 100).astype("int64")
    data["Profit_Paise"] = np.rint(data["Profit_INR"] * 100).astype("int64")
    data["Is_Returned"] = data["Order_Status"].eq("Returned")
    data["Is_Cancelled"] = data["Order_Status"].eq("Cancelled")
    data["Is_Active"] = data["Order_Status"].isin(["Delivered", "Shipped"])
    data["Active_Sales_INR"] = np.where(data["Is_Active"], data["Total_Sales_INR"], 0.0)
    data["Delivered_Sales_INR"] = np.where(
        data["Order_Status"].eq("Delivered"), data["Total_Sales_INR"], 0.0
    )
    data["Excluded_Order_Value_INR"] = np.where(
        data["Is_Active"], 0.0, data["Total_Sales_INR"]
    )
    data["Order_Value_View"] = np.select(
        [data["Order_Status"].eq("Delivered"), data["Order_Status"].eq("Shipped")],
        ["Delivered", "Shipped pipeline"], default="Returned or cancelled"
    )
    metadata = {
        "source_file": path.name, "source_sha256": source_hash,
        "source_rows": len(raw), "source_columns": len(raw.columns),
        "source_start": data["Order_Date_Parsed"].min().strftime("%Y-%m-%d"),
        "source_end": data["Order_Date_Parsed"].max().strftime("%Y-%m-%d"),
        "first_original_date": str(raw["Order_Date"].iloc[0]),
        "last_original_date": str(raw["Order_Date"].iloc[-1]),
        "whitespace_values_changed": whitespace_changes,
        "rows_removed": 0,
    }
    return raw, data, quality, metadata


# %% Reusable pandas and NumPy calculations
def apply_filters(data: pd.DataFrame, *, start_date=None, end_date=None,
                  category="All", state="All", payment="All", fulfillment="All"):
    """Use one common scope for every chart, KPI, and status denominator."""
    mask = pd.Series(True, index=data.index)
    start = pd.Timestamp(start_date).normalize() if start_date else None
    end = pd.Timestamp(end_date).normalize() if end_date else None
    if start is not None and end is not None and start > end:
        raise ValueError("Start date must be on or before end date.")
    if start is not None:
        mask &= data["Order_Date_Parsed"].ge(start)
    if end is not None:
        mask &= data["Order_Date_Parsed"].lt(end + pd.Timedelta(days=1))
    for column, value in [("Category", category), ("Ship_State", state),
                          ("Payment_Method", payment), ("Fulfillment", fulfillment)]:
        if value not in (None, "All"):
            available = sorted(data[column].dropna().unique().tolist())
            if value not in available:
                raise ValueError(f"Unknown {column}: {value!r}. Choose from: {available}")
            mask &= data[column].eq(value)
    return data.loc[mask].copy()


def compute_kpis(frame: pd.DataFrame) -> dict:
    orders = int(frame["Order_ID"].nunique())
    sales = int(frame["Sales_Paise"].sum()) / 100
    profit = int(frame["Profit_Paise"].sum()) / 100
    counts = frame.groupby("Order_Status")["Order_ID"].nunique().reindex(STATUSES, fill_value=0)
    active = frame.loc[frame["Is_Active"]]
    delivered = frame.loc[frame["Order_Status"].eq("Delivered")]
    excluded = frame.loc[~frame["Is_Active"]]
    return {
        "Total_Sales_INR": sales, "Total_Profit_INR": profit,
        "Total_Orders": orders, "Total_Units_Ordered": int(frame["Quantity"].sum()),
        "Average_Order_Value_INR": ratio(sales, orders),
        "Profit_Margin_Pct": 100 * ratio(profit, sales),
        "Delivered_Orders": int(counts["Delivered"]), "Shipped_Orders": int(counts["Shipped"]),
        "Returned_Orders": int(counts["Returned"]), "Cancelled_Orders": int(counts["Cancelled"]),
        "Return_Rate_Pct": 100 * ratio(counts["Returned"], orders),
        "Cancellation_Rate_Pct": 100 * ratio(counts["Cancelled"], orders),
        "Active_Sales_INR": int(active["Sales_Paise"].sum()) / 100,
        "Active_Orders": int(active["Order_ID"].nunique()),
        "Active_Units": int(active["Quantity"].sum()),
        "Delivered_Sales_INR": int(delivered["Sales_Paise"].sum()) / 100,
        "Delivered_Profit_INR": int(delivered["Profit_Paise"].sum()) / 100,
        "Delivered_Units": int(delivered["Quantity"].sum()),
        "Excluded_Order_Value_INR": int(excluded["Sales_Paise"].sum()) / 100,
    }


def summarise_by(frame: pd.DataFrame, column: str) -> pd.DataFrame:
    grouped = frame.groupby(column, observed=True, dropna=False).agg(
        Orders=("Order_ID", "nunique"), Units=("Quantity", "sum"),
        Sales_Paise=("Sales_Paise", "sum"), Profit_Paise=("Profit_Paise", "sum"),
        Returned_Orders=("Is_Returned", "sum"), Cancelled_Orders=("Is_Cancelled", "sum"),
    ).reset_index()
    grouped["Sales_INR"] = grouped.pop("Sales_Paise") / 100
    grouped["Profit_INR"] = grouped.pop("Profit_Paise") / 100
    for name, numerator, denominator in [
        ("Profit_Margin_Pct", grouped["Profit_INR"], grouped["Sales_INR"]),
        ("Return_Rate_Pct", grouped["Returned_Orders"], grouped["Orders"]),
        ("Cancellation_Rate_Pct", grouped["Cancelled_Orders"], grouped["Orders"]),
    ]:
        den = denominator.to_numpy(dtype=float)
        grouped[name] = np.divide(
            numerator.to_numpy(dtype=float) * 100, den,
            out=np.full(len(grouped), np.nan), where=den != 0,
        )
    total = grouped["Sales_INR"].sum()
    grouped["Sales_Share_Pct"] = grouped["Sales_INR"] / total * 100 if total else np.nan
    return grouped.sort_values(["Sales_INR", column], ascending=[False, True], kind="stable").reset_index(drop=True)


def status_summary(frame: pd.DataFrame) -> pd.DataFrame:
    table = summarise_by(frame, "Order_Status").set_index("Order_Status")
    return table.reindex(STATUSES, fill_value=0).reset_index()


def monthly_summary(frame: pd.DataFrame, start_date=None, end_date=None) -> pd.DataFrame:
    if frame.empty:
        return pd.DataFrame(columns=["Month_Start", "Sales_INR", "Profit_INR", "Orders", "Partial_Month"])
    start = pd.Timestamp(start_date or frame["Order_Date_Parsed"].min())
    end = pd.Timestamp(end_date or frame["Order_Date_Parsed"].max())
    month_index = pd.date_range(start.to_period("M").to_timestamp(),
                                end.to_period("M").to_timestamp(), freq="MS")
    table = summarise_by(frame, "Month_Start").set_index("Month_Start")
    table = table.reindex(month_index)
    table.index.name = "Month_Start"
    counts = ["Orders", "Units", "Returned_Orders", "Cancelled_Orders"]
    for c in counts:
        table[c] = table[c].fillna(0).astype(int)
    for c in ["Sales_INR", "Profit_INR"]:
        table[c] = table[c].fillna(0)
    table = table.reset_index()
    table["Partial_Month"] = (table["Month_Start"].lt(start) |
        (table["Month_Start"] + pd.offsets.MonthEnd(0)).gt(end))
    table["Sales_MoM_Pct"] = table["Sales_INR"].pct_change(fill_method=None).replace([np.inf, -np.inf], np.nan) * 100
    table["Profit_MoM_Pct"] = table["Profit_INR"].pct_change(fill_method=None).replace([np.inf, -np.inf], np.nan) * 100
    return table


def comparable_periods(frame: pd.DataFrame, start_date: str, end_date: str):
    """Compare the same completed calendar months in the last two years."""
    start, end = pd.Timestamp(start_date), pd.Timestamp(end_date)
    last_month = end.month if end.is_month_end else end.month - 1
    if last_month < 1 or start > pd.Timestamp(end.year - 1, 1, 1):
        return None
    period_totals = []
    for year in [end.year - 1, end.year]:
        scope = frame.loc[frame["Order_Date_Parsed"].dt.year.eq(year) &
                          frame["Order_Date_Parsed"].dt.month.le(last_month)]
        if scope.empty:
            return None
        period_totals.append(compute_kpis(scope))
    prior, current = period_totals
    return {
        "prior_year": end.year - 1, "current_year": end.year,
        "months": f"Jan–{pd.Timestamp(end.year, last_month, 1):%b}",
        "prior_sales": prior["Total_Sales_INR"], "current_sales": current["Total_Sales_INR"],
        "prior_profit": prior["Total_Profit_INR"], "current_profit": current["Total_Profit_INR"],
        "sales_change_pct": 100 * (ratio(current["Total_Sales_INR"], prior["Total_Sales_INR"]) - 1),
        "profit_change_pct": 100 * (ratio(current["Total_Profit_INR"], prior["Total_Profit_INR"]) - 1),
        "margin_change_pp": current["Profit_Margin_Pct"] - prior["Profit_Margin_Pct"],
    }


# %% Evidence-backed findings and recommendations
def build_findings(frame, tables, kpis, comparison):
    if frame.empty:
        return ["No orders match the selected filters."], []
    category = tables["category"].iloc[0]
    product = tables["product"].iloc[0]
    payment = tables["payment"].iloc[0]
    fulfillment = tables["fulfillment"].iloc[0]
    states = tables["state"].head(3)
    failed = frame.loc[~frame["Is_Active"]]
    failed_categories = summarise_by(failed, "Category")
    failed_leader = failed_categories.iloc[0] if not failed_categories.empty else None
    if comparison:
        trend = (f"{comparison['months']} {comparison['current_year']} versus the same months in "
                 f"{comparison['prior_year']}: recorded sales changed by {comparison['sales_change_pct']:+.2f}% "
                 f"and source profit by {comparison['profit_change_pct']:+.2f}%. Margin changed by "
                 f"{comparison['margin_change_pp']:+.2f} percentage points. Partial final months are excluded.")
    else:
        trend = "The selected period does not support a complete matching prior-year comparison. Use the monthly series descriptively."
    failure_detail = (f" {failed_leader['Category']} contributes "
                      f"{failed_leader['Sales_Share_Pct']:.2f}% of that value." if failed_leader is not None else "")
    findings = [
        trend,
        (f"{category['Category']} contributes {category['Sales_Share_Pct']:.2f}% of recorded sales "
         f"from {100 * ratio(category['Orders'], kpis['Total_Orders']):.2f}% of orders. "
         f"The highest-sales product is {product['Product']} at {money(product['Sales_INR'])}."),
        (f"Returns and cancellations affect {kpis['Returned_Orders'] + kpis['Cancelled_Orders']:,} orders "
         f"and {money(kpis['Excluded_Order_Value_INR'])} of recorded order value "
         f"({100 * ratio(kpis['Excluded_Order_Value_INR'], kpis['Total_Sales_INR']):.2f}% of sales)."
         + failure_detail + " This is associated order value, not a measured accounting loss."),
        (f"{payment['Payment_Method']} contributes {payment['Sales_Share_Pct']:.2f}% of recorded sales; "
         f"{fulfillment['Fulfillment']} contributes {fulfillment['Sales_Share_Pct']:.2f}%. "
         "Channel contributions reflect the observed mix and do not establish causation."),
        (f"{tables['state'].iloc[0]['Ship_State']} leads recorded sales at "
         f"{money(tables['state'].iloc[0]['Sales_INR'])}. "
         f"{', '.join(states['Ship_State'].tolist())} together contribute "
         f"{states['Sales_Share_Pct'].sum():.2f}% of recorded sales."),
    ]
    if failed_leader is not None:
        first_recommendation = (
            f"Investigate {failed_leader['Category']} returns and cancellations first: "
            f"{money(failed_leader['Sales_INR'])} in associated order value. Collect failure reasons and "
            "validate product prices before changing stock or pricing. These data identify a review priority, not a recoverable-sales promise."
        )
    else:
        first_recommendation = "Continue monitoring status outcomes; no returned or cancelled orders occur in this selection."
    fulfillment_index = tables["fulfillment"].set_index("Fulfillment")
    if {"Seller Flex", "Amazon (FBA)"}.issubset(fulfillment_index.index):
        review_evidence = (
            f"Seller Flex's cancellation rate is {fulfillment_index.loc['Seller Flex', 'Cancellation_Rate_Pct']:.2f}%, "
            f"versus {fulfillment_index.loc['Amazon (FBA)', 'Cancellation_Rate_Pct']:.2f}% for FBA. "
        )
    else:
        review_evidence = "Review cancellation rates within comparable category and state groups. "
    recommendations = [
        first_recommendation,
        review_evidence + "Check inventory availability, delivery promises, and cancellation reasons in comparable groups before changing fulfilment allocation.",
        (f"Protect checkout and availability in the largest segments: {payment['Payment_Method']} and "
         f"{', '.join(states['Ship_State'].tolist())}. Use the filters to locate specific product or "
         "fulfilment issues, and measure whether subsequent changes improve outcomes."),
    ]
    return findings, recommendations


# %% Plot helpers and the consolidated management dashboard
def _panel(ax, title):
    ax.set_facecolor("white")
    ax.set_title(title, loc="left", fontsize=14, pad=18, color=COLORS["navy"])
    ax.spines[["top", "right"]].set_visible(False)
    ax.tick_params(axis="both", labelsize=10)


def _bars(ax, labels, values, title, xlabel, color=None, number_format=".1f", wrap=25):
    _panel(ax, title)
    labels = [textwrap.fill(str(label), wrap) for label in labels]
    y = np.arange(len(values))
    colors = color if color is not None else COLORS["blue"]
    bars = ax.barh(y, values, color=colors, height=0.62)
    ax.set_yticks(y, labels)
    ax.invert_yaxis()
    maximum = float(np.max(values)) if len(values) else 0
    ax.set_xlim(0, maximum * 1.22 if maximum > 0 else 1)
    for bar, value in zip(bars, values):
        ax.text(bar.get_width() + maximum * 0.018, bar.get_y() + bar.get_height()/2,
                format(value, number_format), va="center", fontsize=10, color=COLORS["navy"])
    ax.set_xlabel(xlabel, fontsize=10)
    ax.grid(axis="y", visible=False)
    return bars


def _table(ax, frame, title, widths=None, fontsize=11):
    ax.set_axis_off()
    ax.set_title(title, loc="left", fontsize=14, pad=18, color=COLORS["navy"], weight="bold")
    table = ax.table(cellText=frame.values.tolist(), colLabels=frame.columns.tolist(),
                     cellLoc="right", colLoc="right", colWidths=widths,
                     loc="upper left", bbox=[0, 0, 1, 0.96])
    table.auto_set_font_size(False)
    table.set_fontsize(fontsize)
    for (row, col), cell in table.get_celld().items():
        cell.set_edgecolor("white")
        cell.PAD = 0.09
        if row == 0:
            cell.set_facecolor(COLORS["navy"])
            cell.set_text_props(color="white", weight="bold")
        else:
            cell.set_facecolor("#E9F0F8" if row % 2 else "#F7FAFD")
            cell.set_text_props(color=COLORS["navy"])
        if col == 0:
            cell.set_text_props(ha="left")
    return table


def make_dashboard(frame, tables, kpis, start_date, end_date, scope_label="All orders"):
    """Every displayed value is calculated from the same filtered DataFrame."""
    if frame.empty:
        fig, ax = plt.subplots(figsize=(14, 5))
        ax.set_axis_off()
        ax.text(0.5, 0.55, "No orders match these filters", ha="center", fontsize=24)
        ax.text(0.5, 0.38, "Choose a broader date range or another category/state.", ha="center", fontsize=13)
        return fig

    fig = plt.figure(figsize=(22, 26), facecolor=COLORS["paper"])
    fig.text(0.055, 0.976, "AMAZON INDIA", fontsize=29, color=COLORS["navy"], weight="bold")
    fig.text(0.055, 0.955, "Sales and order performance", fontsize=19, color=COLORS["muted"])
    fig.text(0.945, 0.975, f"{pd.Timestamp(start_date):%d %b %Y} – {pd.Timestamp(end_date):%d %b %Y}",
             ha="right", fontsize=13, color=COLORS["muted"])
    fig.text(0.945, 0.955, textwrap.fill(scope_label, 92), ha="right", va="top", fontsize=10, color=COLORS["muted"])
    cards = [
        ("TOTAL SALES · RECORDED", money(kpis["Total_Sales_INR"])),
        ("TOTAL PROFIT · SOURCE", money(kpis["Total_Profit_INR"])),
        ("TOTAL ORDERS", f"{kpis['Total_Orders']:,}"),
        ("TOTAL UNITS ORDERED", f"{kpis['Total_Units_Ordered']:,}"),
        ("AVERAGE ORDER VALUE", money(kpis["Average_Order_Value_INR"], "INR")),
        ("PROFIT MARGIN", percent(kpis["Profit_Margin_Pct"])),
    ]
    left, gap, width = 0.055, 0.012, (0.89 - 5 * 0.012) / 6
    for i, (label, value) in enumerate(cards):
        x = left + i * (width + gap)
        rect = FancyBboxPatch((x, 0.895), width, 0.046, boxstyle="round,pad=0.004,rounding_size=0.004",
                              transform=fig.transFigure, facecolor="white", edgecolor=COLORS["grid"], linewidth=0.6)
        fig.add_artist(rect)
        fig.text(x + 0.008, 0.926, label, fontsize=9, color=COLORS["muted"], weight="bold")
        fig.text(x + 0.008, 0.905, value, fontsize=21, weight="bold", color=COLORS["navy"])
    fig.text(0.055, 0.880,
             "Recorded sales include returned and cancelled orders. Units are ordered quantities. Status value reconciliation is shown below.",
             fontsize=11, color=COLORS["muted"])

    grid = fig.add_gridspec(5, 2, left=0.155, right=0.945, top=0.854, bottom=0.10,
                           hspace=0.61, wspace=0.52, height_ratios=[1.05, 1.25, 1.10, 0.85, 1.35])
    monthly, category = tables["monthly"], tables["category"]
    ax = fig.add_subplot(grid[0, 0])
    _panel(ax, "01  Monthly sales and profit")
    x = np.arange(len(monthly))
    for column, label, color in [("Sales_INR", "Recorded sales", COLORS["blue"]),
                                  ("Profit_INR", "Source profit", COLORS["teal"])]:
        values = monthly[column].to_numpy() / 100_000
        ax.plot(x, values, marker="o", markersize=3, linewidth=2, color=color, label=label)
        if len(values):
            ax.annotate(f"{values[-1]:.1f}", (x[-1], values[-1]), xytext=(4, 5),
                        textcoords="offset points", fontsize=9, color=color)
    step = max(1, int(np.ceil(len(monthly) / 8)))
    ticks = list(range(0, len(monthly), step))
    if len(monthly) - 1 not in ticks:
        ticks.append(len(monthly) - 1)
    ax.set_xticks(ticks, monthly["Month_Start"].dt.strftime("%b %y").iloc[ticks], rotation=35, ha="right")
    ax.set_ylabel("₹ lakh")
    ax.set_ylim(bottom=0)
    ax.legend(loc="upper left", fontsize=9, frameon=False)
    if monthly["Partial_Month"].any():
        ax.text(0, -0.32, "Boundary month is partial; use matched full months for growth.",
                transform=ax.transAxes, fontsize=9, color=COLORS["muted"])

    category_display = pd.DataFrame({
        "Category": category["Category"].map(lambda s: textwrap.fill(s, 23)),
        "Sales ₹ L": category["Sales_INR"].map(lambda v: f"{v/100_000:,.2f}"),
        "Profit ₹ L": category["Profit_INR"].map(lambda v: f"{v/100_000:,.2f}"),
        "Units": category["Units"].map(lambda v: f"{v:,}"),
    })
    _table(fig.add_subplot(grid[0, 1]), category_display, "02  Category performance",
           widths=[0.45, 0.20, 0.20, 0.15], fontsize=10.5)

    products = tables["product"].head(10)
    _bars(fig.add_subplot(grid[1, 0]), products["Product"], products["Sales_INR"].to_numpy()/100_000,
          "Top 10 products by recorded sales", "Recorded sales (₹ lakh)", wrap=24)

    status = tables["status"]
    ax = fig.add_subplot(grid[1, 1])
    _bars(ax, status["Order_Status"], status["Orders"].to_numpy(),
          "03  Order status", "Distinct orders", number_format=",.0f",
          color=[COLORS["teal"], COLORS["blue"], COLORS["amber"], COLORS["red"]])
    ax.xaxis.set_major_locator(MaxNLocator(integer=True))
    ax.text(0, -0.24,
            f"Return rate  {percent(kpis['Return_Rate_Pct'])}     Cancellation rate  {percent(kpis['Cancellation_Rate_Pct'])}\n"
            f"Denominator: all {kpis['Total_Orders']:,} selected orders.",
            transform=ax.transAxes, fontsize=11, color=COLORS["navy"], linespacing=1.7, va="top")

    ax = fig.add_subplot(grid[2, 0])
    _panel(ax, "Returns and cancellations by category")
    y = np.arange(len(category))
    ret = ax.barh(y - 0.17, category["Returned_Orders"], height=0.30, label="Returned", color=COLORS["amber"])
    can = ax.barh(y + 0.17, category["Cancelled_Orders"], height=0.30, label="Cancelled", color=COLORS["red"])
    ax.set_yticks(y, [textwrap.fill(v, 23) for v in category["Category"]])
    ax.invert_yaxis()
    for bars in [ret, can]:
        ax.bar_label(bars, padding=3, fontsize=9, fmt="%.0f")
    max_count = max(category["Returned_Orders"].max(), category["Cancelled_Orders"].max(), 1)
    ax.set_xlim(0, max_count * 1.2)
    ax.set_xlabel("Distinct orders")
    ax.xaxis.set_major_locator(MaxNLocator(integer=True))
    ax.grid(axis="y", visible=False)
    ax.legend(loc="lower right", fontsize=9, frameon=False)

    bridge = pd.DataFrame({
        "Order-value view": ["Recorded: all statuses", "Delivered", "Shipped pipeline",
                             "Returned", "Cancelled", "Active: Delivered + Shipped"],
        "Value ₹ L": [f"{kpis['Total_Sales_INR']/100_000:,.2f}",
                       *[f"{v/100_000:,.2f}" for v in status["Sales_INR"]],
                       f"{kpis['Active_Sales_INR']/100_000:,.2f}"],
    })
    ax = fig.add_subplot(grid[2, 1])
    _table(ax, bridge, "Recorded order value reconciled", widths=[0.70, 0.30], fontsize=11)
    ax.text(0, -0.22,
            f"Returned/cancelled value: {money(kpis['Excluded_Order_Value_INR'])}.\n"
            f"Delivered units: {kpis['Delivered_Units']:,}. Active units: {kpis['Active_Units']:,}.\n"
            "Shipped value is pipeline; excluded value is not proven accounting loss.",
            transform=ax.transAxes, fontsize=9, color=COLORS["muted"], linespacing=1.5)

    for col, key, dimension, title in [
        (0, "payment", "Payment_Method", "04  Payment performance"),
        (1, "fulfillment", "Fulfillment", "Fulfilment performance"),
    ]:
        table = tables[key]
        view = pd.DataFrame({
            "Method": table[dimension].map(lambda s: textwrap.fill(s, 24)),
            "Sales ₹ L": table["Sales_INR"].map(lambda v: f"{v/100_000:,.2f}"),
            "Profit ₹ L": table["Profit_INR"].map(lambda v: f"{v/100_000:,.2f}"),
        })
        _table(fig.add_subplot(grid[3, col]), view, title, widths=[0.48, 0.26, 0.26], fontsize=11)

    states = tables["state"]
    _bars(fig.add_subplot(grid[4, 0]), states["Ship_State"], states["Sales_INR"].to_numpy()/100_000,
          "State-wise recorded sales", "Recorded sales (₹ lakh)", wrap=24)
    state_view = pd.DataFrame({
        "State": states["Ship_State"],
        "Sales ₹ L": states["Sales_INR"].map(lambda v: f"{v/100_000:,.2f}"),
        "Profit ₹ L": states["Profit_INR"].map(lambda v: f"{v/100_000:,.2f}"),
        "Orders": states["Orders"].map(lambda v: f"{v:,}"),
    })
    _table(fig.add_subplot(grid[4, 1]), state_view, "State sales, profit and orders",
           widths=[0.36, 0.22, 0.22, 0.20], fontsize=10.5)

    top_category = category.iloc[0]
    fig.text(0.055, 0.060,
             f"Management focus: {top_category['Category']} contributes {top_category['Sales_Share_Pct']:.2f}% of recorded sales. "
             f"Investigate {money(kpis['Excluded_Order_Value_INR'])} in returned/cancelled order value.",
             fontsize=12, weight="bold", color=COLORS["navy"])
    fig.text(0.055, 0.038,
             "Source: supplied Amazon Sales Data India workbook. ₹ L = lakh; ₹ Cr = crore. "
             "Profit is the supplied profit field. Rates are order-status snapshot rates.\n"
             "All panels use the same selected orders. The source ends on 30 Aug 2026; August is incomplete. "
             "No customer, refund settlement, cost breakdown or status-change dates are provided.",
             fontsize=10, color=COLORS["muted"], linespacing=1.65)
    return fig


# %% Independent reconciliation and output files
def validate_calculations(raw, data, tables, data_path, source_hash):
    checks = []
    def record(name, passed, detail):
        checks.append({"Check": name, "Passed": bool(passed), "Detail": detail})
    k = compute_kpis(data)
    for column, kpi in [("Total_Sales_INR", "Total_Sales_INR"), ("Profit_INR", "Total_Profit_INR")]:
        exact = sum((Decimal(str(value)) for value in raw[column]), Decimal("0"))
        record(f"{column}: independent Decimal total", Decimal(str(k[kpi])) == exact,
               f"Source total {exact:.2f}")
    record("One row per distinct order", len(data) == k["Total_Orders"], f"{len(data):,} rows")
    for key, table in tables.items():
        record(f"{key}: sales reconciliation", np.isclose(table["Sales_INR"].sum(), k["Total_Sales_INR"], atol=0.001, rtol=0), "Grouped sales equal source total")
        record(f"{key}: profit reconciliation", np.isclose(table["Profit_INR"].sum(), k["Total_Profit_INR"], atol=0.001, rtol=0), "Grouped profit equals source total")
        record(f"{key}: orders reconciliation", table["Orders"].sum() == k["Total_Orders"], "Grouped distinct orders partition all orders")
        record(f"{key}: units reconciliation", table["Units"].sum() == k["Total_Units_Ordered"], "Grouped units equal source total")
    record("Recorded = active + excluded value", np.isclose(k["Total_Sales_INR"], k["Active_Sales_INR"] + k["Excluded_Order_Value_INR"], atol=0.001, rtol=0), "No double subtraction of failed statuses")
    chosen_category = sorted(data["Category"].unique())[0]
    subset = apply_filters(data, category=chosen_category)
    expected = raw.loc[raw["Category"].eq(chosen_category), "Total_Sales_INR"].sum()
    filtered_k = compute_kpis(subset)
    record("Category filter recomputes KPI", np.isclose(filtered_k["Total_Sales_INR"], expected, atol=0.001, rtol=0) and filtered_k["Total_Orders"] < k["Total_Orders"], chosen_category)
    combination = apply_filters(data, start_date="2025-01-01", end_date="2025-12-31", state="Maharashtra")
    independent = raw.loc[raw["Ship_State"].eq("Maharashtra") & raw["Order_Date"].str.startswith("2025")]
    record("Date and state filters combine", set(combination["Order_ID"]) == set(independent["Order_ID"]), "Maharashtra during 2025")
    record("Source bytes unchanged", hashlib.sha256(Path(data_path).read_bytes()).hexdigest() == source_hash, source_hash)
    result = pd.DataFrame(checks)
    if not result["Passed"].all():
        raise AssertionError(result.loc[~result["Passed"]].to_string(index=False))
    return result


def _summary_report(kpis, findings, recommendations, metadata, comparison, status):
    metrics = pd.DataFrame([
        ("Recorded order sales", money(kpis["Total_Sales_INR"], "INR")),
        ("Source profit", money(kpis["Total_Profit_INR"], "INR")),
        ("Distinct orders", f"{kpis['Total_Orders']:,}"),
        ("Units ordered", f"{kpis['Total_Units_Ordered']:,}"),
        ("Average recorded order value", money(kpis["Average_Order_Value_INR"], "INR")),
        ("Source profit margin", percent(kpis["Profit_Margin_Pct"])),
        ("Return rate", percent(kpis["Return_Rate_Pct"])),
        ("Cancellation rate", percent(kpis["Cancellation_Rate_Pct"])),
    ], columns=["Metric", "Result"])
    status_display = status[["Order_Status", "Orders", "Units", "Sales_INR", "Profit_INR"]].copy()
    for c in ["Sales_INR", "Profit_INR"]:
        status_display[c] = status_display[c].map(lambda v: money(v, "INR"))
    findings_text = "\n\n".join(f"{i}. {v}" for i, v in enumerate(findings, 1))
    recommendations_text = "\n\n".join(f"{i}. {v}" for i, v in enumerate(recommendations, 1))
    return f"""# Amazon India sales analysis

## Scope and headline results

Source: `{metadata['source_file']}`, worksheet `Sheet1`, {metadata['source_rows']:,} source rows and {metadata['source_columns']} source columns. Source coverage: {metadata['source_start']} to {metadata['source_end']}. This report uses: **{metadata['scope_label']}**.

{markdown_table(metrics)}

## Status reconciliation

{markdown_table(status_display)}

Recorded sales include all four statuses. Active order value (Delivered + Shipped) is **{money(kpis['Active_Sales_INR'])}**. Delivered-only order value is **{money(kpis['Delivered_Sales_INR'])}**. Returned/cancelled order value is **{money(kpis['Excluded_Order_Value_INR'])}**. Shipped orders remain pipeline. These are operational order-value views, not independently verified recognized revenue or cash collections.

The brief's units KPI is reported as **units ordered**, because the source includes returned/cancelled quantities. Delivered units are **{kpis['Delivered_Units']:,}**; active units are **{kpis['Active_Units']:,}**. Both are also displayed in the dashboard.

## Five findings

{findings_text}

## Three recommended actions

{recommendations_text}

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

All source rows are retained. The original workbook and its date text are unchanged. A separate working copy parses dates, normalizes surrounding whitespace, and adds calendar, integer-paise and status fields. This source required {metadata['whitespace_values_changed']} whitespace changes. Validation covers missing cells, duplicate rows/order IDs, date and numeric parsing, quantity/discount ranges, the discounted-sales formula, exact Decimal sums, grouped reconciliations, source-file hash preservation, and changed filter selections. See `data_quality.csv` and `validation_checks.csv` beside this report.

## Limits on interpretation

The analysis describes only the supplied workbook; its provenance does not establish actual Amazon company performance. Profit cannot be independently recomputed without costs. There are no customer identifiers, refund or settlement cash flows, return/cancellation reasons, delivery dates, or status-change dates. Rates are status snapshots grouped by order date, not time-to-return or event-month rates. The source ends on 30 August 2026, so the final month is partial. Comparable growth uses the same complete months in both years. Payment/fulfilment differences are descriptive and may reflect category/state mix. Product prices span unusually wide ranges; values are preserved pending source-owner verification. Low sales alone do not prove poor product performance because inventory, exposure, and targets are unavailable.

## Reproducibility

Run `python amazon_sales_analysis.py` from the project root. Filters are documented by `python amazon_sales_analysis.py --help`. Full-data exports and filtered exports have separate folders. The companion notebook runs the same Python functions step by step.

Original source SHA-256: `{metadata['source_sha256']}`.

The supplied requirements are in `docs/Project_Brief.pdf` (pages 2–5) and `docs/Submission_Guidelines.pdf` (pages 1–7). `docs/Requirements_Checklist.md` maps the implementation to all 25 business requirements.
"""


def run_analysis(data_path=DEFAULT_DATA, output_dir=PROJECT_DIR, *, start_date=None,
                 end_date=None, category="All", state="All", payment="All",
                 fulfillment="All", show=False, verbose=True):
    raw, data, quality, metadata = load_and_prepare(data_path)
    all_tables = {name: summarise_by(data, dimension) for name, dimension in [
        ("category", "Category"), ("product", "Product"), ("payment", "Payment_Method"),
        ("fulfillment", "Fulfillment"), ("state", "Ship_State")
    ]}
    all_tables["status"] = status_summary(data)
    all_tables["monthly"] = monthly_summary(data, metadata["source_start"], metadata["source_end"])
    validation = validate_calculations(raw, data, all_tables, data_path, metadata["source_sha256"])
    frame = apply_filters(data, start_date=start_date, end_date=end_date,
                          category=category, state=state, payment=payment, fulfillment=fulfillment)
    if frame.empty:
        raise ValueError("No orders match the filters. Choose a broader range or another selection.")
    scope_start = max(pd.Timestamp(start_date or metadata["source_start"]), pd.Timestamp(metadata["source_start"]))
    scope_end = min(pd.Timestamp(end_date or metadata["source_end"]), pd.Timestamp(metadata["source_end"]))
    filter_values = {"Start": start_date, "End": end_date, "Category": category,
                     "State": state, "Payment": payment, "Fulfillment": fulfillment}
    selected = [f"{key}: {value}" for key, value in filter_values.items() if value not in (None, "All")]
    metadata["scope_label"] = "; ".join(selected) if selected else "All orders; all dates and dimensions"
    metadata["scope_start"], metadata["scope_end"] = scope_start.strftime("%Y-%m-%d"), scope_end.strftime("%Y-%m-%d")
    metadata["selected_orders"] = len(frame)
    tables = {name: summarise_by(frame, dimension) for name, dimension in [
        ("category", "Category"), ("product", "Product"), ("payment", "Payment_Method"),
        ("fulfillment", "Fulfillment"), ("state", "Ship_State")
    ]}
    tables["status"] = status_summary(frame)
    tables["monthly"] = monthly_summary(frame, scope_start, scope_end)
    kpis = compute_kpis(frame)
    comparison = comparable_periods(frame, metadata["scope_start"], metadata["scope_end"])
    findings, recommendations = build_findings(frame, tables, kpis, comparison)
    figure = make_dashboard(frame, tables, kpis, scope_start, scope_end, metadata["scope_label"])

    root = Path(output_dir).resolve()
    filtered = bool(selected)
    report_dir = root / "reports" / ("filtered" if filtered else "")
    screenshot_dir = root / "screenshots" / ("filtered" if filtered else "")
    table_dir = report_dir / "tables"
    for folder in [report_dir, screenshot_dir, table_dir, root / "data"]:
        folder.mkdir(parents=True, exist_ok=True)
    figure.savefig(screenshot_dir / "dashboard.png", dpi=160)
    figure.savefig(screenshot_dir / "dashboard.pdf")
    if show:
        plt.show()
    plt.close(figure)

    for name, table in tables.items():
        table.to_csv(table_dir / f"{name}_performance.csv", index=False, float_format="%.6f", date_format="%Y-%m-%d")
    tables["product"].head(10).to_csv(table_dir / "top_10_products.csv", index=False, float_format="%.6f")
    pd.DataFrame(kpis.items(), columns=["Metric", "Value"]).to_csv(table_dir / "kpis.csv", index=False)
    price_review = frame.groupby(["Category", "Product"], observed=True)["Unit_Price_INR"].agg(["min", "median", "max", "count"]).reset_index()
    price_review.to_csv(table_dir / "product_price_review.csv", index=False, float_format="%.2f")
    quality.to_csv(report_dir / "data_quality.csv", index=False)
    validation.to_csv(report_dir / "validation_checks.csv", index=False)
    if not filtered:
        data.to_csv(root / "data" / "cleaned_amazon_sales.csv", index=False, date_format="%Y-%m-%d")
        pd.DataFrame(DATA_DICTIONARY.items(), columns=["Column", "Meaning"]).to_csv(table_dir / "data_dictionary.csv", index=False)
    (report_dir / "Analysis_Summary.md").write_text(
        _summary_report(kpis, findings, recommendations, metadata, comparison, tables["status"]), encoding="utf-8"
    )
    # JSON metadata omits machine-specific paths and preserves portable provenance.
    (report_dir / "run_metadata.json").write_text(json.dumps(metadata, indent=2, ensure_ascii=False), encoding="utf-8")
    comparison_path = report_dir / "comparable_periods.json"
    if comparison:
        comparison_path.write_text(json.dumps(comparison, indent=2, ensure_ascii=False), encoding="utf-8")
    elif comparison_path.exists():
        comparison_path.unlink()  # Remove a result from an earlier, different filter selection.
    if verbose:
        print("AMAZON INDIA SALES ANALYSIS")
        print(f"Scope: {metadata['scope_label']}")
        print(f"Recorded sales: {money(kpis['Total_Sales_INR'], 'INR')} ({money(kpis['Total_Sales_INR'])})")
        print(f"Source profit: {money(kpis['Total_Profit_INR'], 'INR')}")
        print(f"Orders: {kpis['Total_Orders']:,} | Units ordered: {kpis['Total_Units_Ordered']:,}")
        print(f"AOV: {money(kpis['Average_Order_Value_INR'], 'INR')} | Margin: {percent(kpis['Profit_Margin_Pct'])}")
        print(f"Return rate: {percent(kpis['Return_Rate_Pct'])} | Cancellation rate: {percent(kpis['Cancellation_Rate_Pct'])}")
        print(f"Active sales: {money(kpis['Active_Sales_INR'])} | Delivered-only: {money(kpis['Delivered_Sales_INR'])}")
        print(f"Validation: {len(quality) + len(validation)} checks passed.")
        print(f"Dashboard image: {screenshot_dir / 'dashboard.png'}")
        print(f"Dashboard PDF: {screenshot_dir / 'dashboard.pdf'}")
        print(f"Detailed report: {report_dir / 'Analysis_Summary.md'}")
    return {"raw": raw, "data": data, "selected": frame, "quality": quality,
            "validation": validation, "metadata": metadata, "tables": tables,
            "kpis": kpis, "comparison": comparison, "findings": findings,
            "recommendations": recommendations, "report_dir": report_dir,
            "screenshot_dir": screenshot_dir}


# %% Command-line entry point for VS Code's terminal and debugger
def main(argv=None):
    parser = argparse.ArgumentParser(description="Analyze the supplied Amazon India workbook and export a complete dashboard.")
    parser.add_argument("--data", type=Path, default=DEFAULT_DATA, help="Path to original Excel workbook")
    parser.add_argument("--output-dir", type=Path, default=PROJECT_DIR, help="Project root for generated outputs")
    parser.add_argument("--start-date", help="Inclusive start date, YYYY-MM-DD")
    parser.add_argument("--end-date", help="Inclusive end date, YYYY-MM-DD")
    parser.add_argument("--category", default="All", help="Exact category label, or All")
    parser.add_argument("--state", default="All", help="Exact shipping state label, or All")
    parser.add_argument("--payment", default="All", help="Exact payment method label, or All")
    parser.add_argument("--fulfillment", default="All", help="Exact fulfilment label, or All")
    parser.add_argument("--show", action="store_true", help="Also open the chart in a local plot window")
    args = parser.parse_args(argv)
    try:
        run_analysis(data_path=args.data, output_dir=args.output_dir,
                     start_date=args.start_date, end_date=args.end_date, category=args.category,
                     state=args.state, payment=args.payment, fulfillment=args.fulfillment, show=args.show)
    except (FileNotFoundError, ValueError, AssertionError) as exc:
        parser.exit(status=1, message=f"Analysis could not finish: {exc}\n")


if __name__ == "__main__":
    main()
