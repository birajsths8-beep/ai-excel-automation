"""Build the PNG charts and results_summary.md from the cleaned sample.

Reads data/cleaned/car_sales_clean.csv (20,000 rows) and writes:
- outputs/revenue_by_make.png        (top 10 makes by revenue)
- outputs/units_by_month.png         (units + average price by sale month)
- outputs/avg_price_by_body.png      (average price by body type, top 8)
- outputs/results_summary.md         (real verified numbers, regenerated
  every run -- the README quotes these same numbers)
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

BASE = Path(__file__).resolve().parents[1]
CLEAN = BASE / "data" / "cleaned" / "car_sales_clean.csv"
OUT = BASE / "outputs"

plt.rcParams.update({"font.size": 10, "axes.titlesize": 12, "figure.dpi": 150})


def main() -> None:
    df = pd.read_csv(CLEAN, parse_dates=["saledate"])
    OUT.mkdir(parents=True, exist_ok=True)
    n = len(df)
    revenue = df["sellingprice"].sum()
    mean_price = df["sellingprice"].mean()
    median_price = df["sellingprice"].median()

    # 1. Revenue by make, top 10
    by_make = (df.groupby("make")["sellingprice"]
                 .agg(["sum", "size"]).sort_values("sum", ascending=False).head(10))
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.barh(by_make.index[::-1], by_make["sum"][::-1] / 1e6, color="#2563eb")
    ax.set_xlabel("Revenue ($ millions)")
    ax.set_title(f"Revenue by make — top 10 (n={n:,} US car sales, sample)")
    for i, v in enumerate(by_make["sum"][::-1] / 1e6):
        ax.text(v + 0.3, i, f"${v:.1f}M", va="center")
    fig.tight_layout()
    fig.savefig(OUT / "revenue_by_make.png")
    plt.close(fig)

    # 2. Units + average price by month
    monthly = df.groupby("sale_month").agg(units=("sellingprice", "size"),
                                           avg=("sellingprice", "mean"))
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.bar(monthly.index, monthly["units"], color="#2563eb", label="Units sold")
    ax.set_ylabel("Units sold")
    ax.set_title("Units sold and average price by sale month")
    ax2 = ax.twinx()
    ax2.plot(monthly.index, monthly["avg"], color="#dc2626", marker="o",
             label="Average price")
    ax2.set_ylabel("Average price ($)")
    for i, (u, a) in enumerate(zip(monthly["units"], monthly["avg"])):
        ax.text(i, u + 150, f"{u:,}", ha="center")
        ax2.text(i, a + 400, f"${a:,.0f}", ha="center", color="#dc2626")
    fig.tight_layout()
    fig.savefig(OUT / "units_by_month.png")
    plt.close(fig)

    # 3. Average price by body type, top 8 by units
    by_body = (df.groupby("body")["sellingprice"]
                 .agg(["mean", "size"]).sort_values("size", ascending=False).head(8))
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.bar(by_body.index, by_body["mean"], color="#059669")
    ax.set_ylabel("Average selling price ($)")
    ax.set_title("Average price by body type (top 8 by units sold)")
    plt.setp(ax.get_xticklabels(), rotation=30, ha="right")
    for i, v in enumerate(by_body["mean"]):
        ax.text(i, v + 300, f"${v:,.0f}", ha="center")
    fig.tight_layout()
    fig.savefig(OUT / "avg_price_by_body.png")
    plt.close(fig)

    top_make = df.groupby("make")["sellingprice"].sum().sort_values(ascending=False)
    top_model = (df.groupby(["make", "model"])["sellingprice"].sum()
                   .sort_values(ascending=False).head(5))
    monthly_md = "\n".join(
        f"| {m} | {int(r.units):,} | ${r.revenue:,.0f} | ${r.avg:,.2f} |"
        for m, r in df.groupby("sale_month")
                      .agg(units=("sellingprice", "size"),
                           revenue=("sellingprice", "sum"),
                           avg=("sellingprice", "mean")).iterrows())
    top_makes_md = "\n".join(
        f"| {make} | {int(by_make.loc[make, 'size']):,} | "
        f"${by_make.loc[make, 'sum']:,.0f} |" for make in by_make.index)
    top_models_md = "\n".join(
        f"| {make} {model} | ${rev:,.0f} |" for (make, model), rev in top_model.items())

    summary = f"""# Results summary — US car sales (cleaned sample)

Source: https://raw.githubusercontent.com/ccfd/courses_data/refs/heads/stat1/cars.csv
(full file 402,928 rows; this sample is a reproducible 20,000-row random
sample, random_state=42, after dropping 7,231 rows with a missing make/model
in the full file. No licence is stated in the source repo.)

## Sample
- Rows: {n:,}
- Sale dates: {df['saledate'].min().date()} to {df['saledate'].max().date()}
- Vehicle years: {int(df['year'].min())}–{int(df['year'].max())} (median {int(df['year'].median())})
- Makes: {df['make'].nunique()} | Models: {df['model'].nunique()} | States: {df['state'].nunique()}
- Median odometer: {df['odometer'].median():,.0f} miles | Median vehicle age: {int(df['vehicle_age'].median())} years

## Money
- Total revenue: ${revenue:,.0f}
- Average price: ${mean_price:,.2f} | Median price: ${median_price:,.0f}
- Cheapest sale: ${df['sellingprice'].min():,.0f} | Most expensive: ${df['sellingprice'].max():,.0f}
- Average price vs MMR (market value): ${df['sellingprice'].mean() - df['mmr'].mean():,.2f}
  (mean MMR ${df['mmr'].mean():,.2f})

## Sales by month
| Sale month | Units | Revenue | Average price |
|---|---|---|---|
{monthly_md}

Note: sale dates cover only 16 Dec 2014 – 11 Mar 2015, so December and March
are partial months. There is no year-over-year comparison to make -- see the
README / Power BI guide, which uses month-over-month instead.

## Top 10 makes by revenue
| Make | Units | Revenue |
|---|---|---|
{top_makes_md}

## Top 5 make-models by revenue
| Make Model | Revenue |
|---|---|
{top_models_md}

## Body types (top 3 by units)
| Body | Units | Average price |
|---|---|---|
""" + "\n".join(
        f"| {b} | {int(r['size']):,} | ${r['mean']:,.0f} |"
        for b, r in df.groupby("body")["sellingprice"]
                      .agg(["mean", "size"]).sort_values("size", ascending=False)
                      .head(3).iterrows())
    (OUT / "results_summary.md").write_text(summary)
    print(f"Wrote 3 charts + results_summary.md")
    print(f"Sample: {n:,} rows, revenue ${revenue:,.0f}, mean ${mean_price:,.2f}")


if __name__ == "__main__":
    main()
