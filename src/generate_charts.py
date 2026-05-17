"""Generate polished dashboard charts for the SmartMarket report.

Reads the exported query-result CSVs in outputs/query_results/ and writes
styled PNG charts to outputs/charts/. The styling matches the LaTeX report:
navy/blue palette, currency-formatted axes, clean spines, large fonts.

Run:  python3 src/generate_charts.py
"""
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import pandas as pd

# --------------------------------------------------------------- paths
ROOT = Path(__file__).resolve().parents[1]
QR = ROOT / "outputs" / "query_results"
OUT = ROOT / "outputs" / "charts"
OUT.mkdir(parents=True, exist_ok=True)

# --------------------------------------------------------------- palette
NAVY = "#1F3A5F"
BLUE = "#2E86AB"
TEAL = "#2E6F8E"
AMBER = "#B5651D"
GRID = "#C9D4DF"
BARS = [BLUE, TEAL, AMBER, "#5B8C5A", "#8E6C8A", "#C24E4E"]

plt.rcParams.update({
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.edgecolor": GRID,
    "axes.labelcolor": NAVY,
    "axes.titlecolor": NAVY,
    "axes.titlesize": 15,
    "axes.titleweight": "bold",
    "axes.labelsize": 11,
    "xtick.color": NAVY,
    "ytick.color": NAVY,
    "xtick.labelsize": 10,
    "ytick.labelsize": 10,
    "font.family": "DejaVu Sans",
})


def _style(ax, grid_axis="y"):
    """Apply the shared house style to an axis."""
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(GRID)
    ax.grid(axis=grid_axis, color=GRID, linewidth=0.8, alpha=0.7)
    ax.set_axisbelow(True)


def _money(x, _pos):
    """Format an axis value as a compact currency string."""
    if abs(x) >= 1_000_000:
        return f"{x / 1_000_000:.1f}M"
    if abs(x) >= 1_000:
        return f"{x / 1_000:.0f}K"
    return f"{x:.0f}"


def save(fig, name):
    path = OUT / name
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"  wrote {path.relative_to(ROOT)}")


# --------------------------------------------------------------- 1. monthly trend
def monthly_revenue_trend():
    df = pd.read_csv(QR / "03_time_sales_trends.csv").sort_values("month")
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.plot(df["month_name"], df["total_revenue"], color=BLUE,
            linewidth=2.6, marker="o", markersize=7,
            markerfacecolor=NAVY, markeredgecolor="white", zorder=3)
    ax.fill_between(df["month_name"], df["total_revenue"],
                    df["total_revenue"].min() * 0.97, color=BLUE, alpha=0.10)
    ax.set_title("Monthly Net Sales Trend")
    ax.set_ylabel("Revenue (EGP)")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_money))
    ax.margins(x=0.03)
    plt.setp(ax.get_xticklabels(), rotation=35, ha="right")
    _style(ax)
    save(fig, "monthly_revenue_trend.png")


# --------------------------------------------------------------- 2. category revenue
def category_revenue():
    df = (pd.read_csv(QR / "02_category_revenue_profit.csv")
          .groupby("category", as_index=False)
          .agg(total_revenue=("total_revenue", "sum"),
               total_profit=("total_profit", "sum"))
          .sort_values("total_revenue", ascending=False))
    x = range(len(df))
    width = 0.4
    fig, ax = plt.subplots(figsize=(9, 4.6))
    ax.bar([i - width / 2 for i in x], df["total_revenue"], width,
           label="Revenue", color=BLUE)
    ax.bar([i + width / 2 for i in x], df["total_profit"], width,
           label="Profit", color=AMBER)
    ax.set_title("Revenue and Profit by Product Category")
    ax.set_ylabel("EGP")
    ax.set_xticks(list(x))
    ax.set_xticklabels(df["category"])
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_money))
    ax.legend(frameon=False, fontsize=10)
    _style(ax)
    save(fig, "category_revenue.png")


# --------------------------------------------------------------- 3. payment mix
def payment_mix():
    df = (pd.read_csv(QR / "05_payment_method_usage.csv")
          .sort_values("revenue_share_pct", ascending=True))
    fig, ax = plt.subplots(figsize=(9, 4.6))
    bars = ax.barh(df["payment_method"], df["revenue_share_pct"], color=TEAL)
    bars[-1].set_color(NAVY)
    for rect, val in zip(bars, df["revenue_share_pct"]):
        ax.text(val + 0.6, rect.get_y() + rect.get_height() / 2,
                f"{val:.1f}%", va="center", fontsize=10, color=NAVY)
    ax.set_title("Revenue Share by Payment Method")
    ax.set_xlabel("Share of total revenue (%)")
    ax.set_xlim(0, df["revenue_share_pct"].max() * 1.18)
    _style(ax, grid_axis="x")
    save(fig, "payment_mix.png")


# --------------------------------------------------------------- 4. region performance
def region_performance():
    df = (pd.read_csv(QR / "06_city_region_performance.csv")
          .groupby("region", as_index=False)
          .agg(total_revenue=("total_revenue", "sum"))
          .sort_values("total_revenue", ascending=False))
    fig, ax = plt.subplots(figsize=(9, 4.6))
    bars = ax.bar(df["region"], df["total_revenue"],
                  color=BARS[:len(df)], width=0.62)
    for rect, val in zip(bars, df["total_revenue"]):
        ax.text(rect.get_x() + rect.get_width() / 2, val,
                _money(val, None), ha="center", va="bottom",
                fontsize=9, color=NAVY)
    ax.set_title("Total Revenue by Region")
    ax.set_ylabel("Revenue (EGP)")
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(_money))
    ax.margins(y=0.14)
    _style(ax)
    save(fig, "region_performance.png")


# --------------------------------------------------------------- 5. supplier profit
def supplier_profit():
    df = (pd.read_csv(QR / "09_supplier_profitability.csv")
          .sort_values("total_profit", ascending=False)
          .head(8)
          .sort_values("total_profit", ascending=True))
    fig, ax = plt.subplots(figsize=(9, 4.6))
    bars = ax.barh(df["supplier_name"], df["total_profit"], color=TEAL)
    bars[-1].set_color(NAVY)
    for rect, val in zip(bars, df["total_profit"]):
        ax.text(val, rect.get_y() + rect.get_height() / 2,
                "  " + _money(val, None), va="center",
                fontsize=9, color=NAVY)
    ax.set_title("Top Suppliers by Total Profit")
    ax.set_xlabel("Profit (EGP)")
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(_money))
    ax.margins(x=0.13)
    _style(ax, grid_axis="x")
    save(fig, "supplier_profit.png")


# --------------------------------------------------------------- 6. inventory risk
def inventory_risk():
    df = (pd.read_csv(QR / "07_inventory_attention.csv")
          .sort_values("recent_sales_velocity_30d", ascending=False)
          .head(8)
          .sort_values("recent_sales_velocity_30d", ascending=True))
    label = df["product_name"] + "  (" + df["city"] + ")"
    fig, ax = plt.subplots(figsize=(9, 4.6))
    bars = ax.barh(label, df["recent_sales_velocity_30d"], color=AMBER)
    for rect, oh, rt in zip(bars, df["on_hand_qty"], df["reorder_threshold"]):
        ax.text(rect.get_width(), rect.get_y() + rect.get_height() / 2,
                f"  on hand {oh} / reorder {rt}", va="center",
                fontsize=8.5, color=NAVY)
    ax.set_title("Inventory Attention: Highest-Velocity Low-Stock Items")
    ax.set_xlabel("Recent sales velocity (units / day, 30d)")
    ax.margins(x=0.30)
    _style(ax, grid_axis="x")
    save(fig, "inventory_risk.png")


if __name__ == "__main__":
    print("Generating dashboard charts ...")
    monthly_revenue_trend()
    category_revenue()
    payment_mix()
    region_performance()
    supplier_profit()
    inventory_risk()
    print("Done.")
