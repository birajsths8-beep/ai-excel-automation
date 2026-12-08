"""Clean the US car sales data and build the sample used everywhere else.

Default: a reproducible 20,000-row random sample (random_state=42) of the
full 402,928-row file. The full file is 44 MB and 402,928 rows -- far too
big for a readable Excel workbook -- so the Excel report, the charts and
the Power BI starter data all use this sample. Use --full to write the
full cleaned file instead (powerbi/ and Excel still use the sample).

Cleaning rules (every rule is also taught in the README, Chapter 1):
1. Parse saledate to a date; add sale_month (YYYY-MM) and sale_year.
2. Drop rows with a missing make or model (7,167 / 7,231 rows in the full
   file) -- a sale with no make cannot be grouped by brand.
3. Fill missing transmission with "Unknown" (44,193 rows in the full file)
   instead of deleting them; a missing transmission is not a bad sale.
4. Fill the 134 missing odometer values with the median odometer.
5. Trim whitespace and title-case make / model / body / color / state.
6. Add vehicle_age = sale year - year, and price_band
   (Under $5k / $5k-$10k / $10k-$15k / $15k-$20k / $20k+).
7. Drop exact duplicate rows.
8. Keep sellingprice as-is, including the $1 minimum and $230,000 maximum
   in the full file -- they are real values in the source, not typos we
   can prove, so they are flagged in results_summary.md, not deleted.

Outputs:
- data/cleaned/car_sales_clean.csv  (20,000-row sample, or full with --full)
- data/cleaned/sample_1000.csv     (first 1,000 rows of the cleaned sample)
"""
import argparse
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parents[1]
RAW = BASE / "data" / "raw" / "us_car_sales.csv"
CLEAN = BASE / "data" / "cleaned" / "car_sales_clean.csv"
SAMPLE = BASE / "data" / "cleaned" / "sample_1000.csv"
SAMPLE_N = 20_000
SEED = 42


def price_band(price: float) -> str:
    if price < 5_000:
        return "Under $5k"
    if price < 10_000:
        return "$5k-$10k"
    if price < 15_000:
        return "$10k-$15k"
    if price < 20_000:
        return "$15k-$20k"
    return "$20k+"


def clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df["saledate"] = pd.to_datetime(df["saledate"], errors="coerce")
    df = df.dropna(subset=["saledate"])
    df["sale_month"] = df["saledate"].dt.strftime("%Y-%m")
    df["sale_year"] = df["saledate"].dt.year
    before = len(df)
    df = df.dropna(subset=["make", "model"])
    print(f"Dropped {before - len(df):,} rows with missing make/model")
    df["transmission"] = df["transmission"].fillna("Unknown")
    for col in ["body", "color", "interior"]:
        df[col] = df[col].fillna("Unknown")
    median_odo = df["odometer"].median()
    df["odometer"] = df["odometer"].fillna(median_odo)
    for col in ["make", "model", "body", "color", "interior"]:
        df[col] = df[col].astype(str).str.strip().str.title()
    # Title-case mangles acronyms, so restore them.
    df["make"] = df["make"].replace({"Bmw": "BMW", "Gmc": "GMC"})
    df["body"] = df["body"].replace({"Suv": "SUV"})
    df["state"] = df["state"].astype(str).str.strip().str.upper()
    df["vehicle_age"] = df["sale_year"] - df["year"]
    df["price_band"] = df["sellingprice"].apply(price_band)
    df = df.drop_duplicates()
    cols = ["saledate", "sale_month", "year", "vehicle_age", "make", "model",
            "body", "transmission", "state", "color", "interior", "condition",
            "odometer", "mmr", "sellingprice", "price_band", "vin"]
    return df[[c for c in cols if c in df.columns]]


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--full", action="store_true",
                    help="clean the whole file instead of a 20,000-row sample")
    args = ap.parse_args()
    df = pd.read_csv(RAW, low_memory=False)
    print(f"Raw: {len(df):,} rows, {len(df.columns)} columns")
    df = clean(df)
    print(f"Cleaned (full): {len(df):,} rows")
    if not args.full:
        df = df.sample(n=min(SAMPLE_N, len(df)), random_state=SEED)
        df = df.sort_values("saledate").reset_index(drop=True)
        print(f"Sampled: {len(df):,} rows (random_state={SEED})")
    CLEAN.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(CLEAN, index=False)
    df.head(1000).to_csv(SAMPLE, index=False)
    print(f"Wrote {CLEAN} ({len(df):,} rows)")
    print(f"Wrote {SAMPLE}")
    print(f"Revenue ${df['sellingprice'].sum():,.0f} | "
          f"mean ${df['sellingprice'].mean():,.2f} | "
          f"median ${df['sellingprice'].median():,.0f} | "
          f"makes {df['make'].nunique()} | "
          f"sales {df['saledate'].min().date()} to {df['saledate'].max().date()}")


if __name__ == "__main__":
    main()
