"""Build a dashboard-style preview PNG for the Power BI dashboard.

This is a PREVIEW only, built with matplotlib -- it is not a .pbix file.
It shows the layout the Power BI guide in the README builds: KPI tiles,
revenue by make, monthly trend, and body-type share, all from the cleaned
20,000-row sample. The real dashboard is built in Power BI Desktop from
powerbi/car_sales_clean.csv + powerbi/measures.dax.
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

BASE = Path(__file__).resolve().parents[1]
CLEAN = BASE / "data" / "cleaned" / "car_sales_clean.csv"
OUT = BASE / "powerbi" / "dashboard_preview.png"


def main() -> None:
    df = pd.read_csv(CLEAN, parse_dates=["saledate"])
    n = len(df)
    revenue = df["sellingprice"].sum()
    mean_price = df["sellingprice"].mean()
    median_price = df["sellingprice"].median()

    fig = plt.figure(figsize=(12, 7))
    fig.suptitle("US Car Sales — Power BI Dashboard (PREVIEW — build the real "
                 "dashboard in Power BI Desktop)", fontsize=13, fontweight="bold")
    gs = fig.add_gridspec(3, 3, height_ratios=[0.6, 1.4, 1.4], hspace=0.45, wspace=0.35)

    # KPI tiles
    for i, (label, value) in enumerate([
            ("Total Revenue", f"${revenue / 1e6:.1f}M"),
            ("Units Sold", f"{n:,}"),
            ("Average Price", f"${mean_price:,.0f}")]):
        ax = fig.add_subplot(gs[0, i])
        ax.axis("off")
        ax.text(0.5, 0.65, value, ha="center", va="center",
                fontsize=20, fontweight="bold", color="#1e3a5f")
        ax.text(0.5, 0.25, label, ha="center", va="center", fontsize=11)
        ax.set_facecolor("#eef2f7")

    # Revenue by make, top 8
    by_make = df.groupby("make")["sellingprice"].sum().sort_values(ascending=False).head(8)
    ax = fig.add_subplot(gs[1, 0:2])
    ax.barh(by_make.index[::-1], by_make.values[::-1] / 1e6, color="#2563eb")
    ax.set_xlabel("Revenue ($M)")
    ax.set_title("Revenue by make (top 8)")

    # Monthly units
    monthly = df.groupby("sale_month").size()
    ax = fig.add_subplot(gs[1, 2])
    ax.plot(monthly.index, monthly.values, marker="o", color="#dc2626")
    ax.set_title("Units by sale month")
    ax.set_ylabel("Units")
    plt.setp(ax.get_xticklabels(), rotation=30, ha="right")

    # Body share
    body = df.groupby("body").size().sort_values(ascending=False)
    top = body.head(5)
    other = pd.Series({"Other": body.iloc[5:].sum()})
    share = pd.concat([top, other])
    ax = fig.add_subplot(gs[2, 0])
    ax.pie(share.values, labels=share.index, autopct="%1.0f%%", startangle=90,
           colors=["#2563eb", "#059669", "#d97706", "#7c3aed", "#dc2626", "#94a3b8"])
    ax.set_title("Units by body type")

    # Average price by month
    avg_m = df.groupby("sale_month")["sellingprice"].mean()
    ax = fig.add_subplot(gs[2, 1:])
    ax.bar(avg_m.index, avg_m.values, color="#059669")
    ax.set_ylabel("Average price ($)")
    ax.set_title("Average price by sale month")
    for i, v in enumerate(avg_m.values):
        ax.text(i, v + 200, f"${v:,.0f}", ha="center")

    fig.text(0.5, 0.01,
             f"Preview from the cleaned sample (n={n:,}, {df['saledate'].min().date()} to "
             f"{df['saledate'].max().date()}). Median price ${median_price:,.0f}.",
             ha="center", fontsize=9, color="#555555")
    fig.savefig(OUT, dpi=150, bbox_inches="tight")
    print(f"Wrote {OUT}")


if __name__ == "__main__":
    main()
