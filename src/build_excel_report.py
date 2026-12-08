"""Build the automated Excel report with openpyxl.

Reads data/cleaned/car_sales_clean.csv (20,000 rows) and writes
outputs/car_sales_excel_report.xlsx with four sheets:

- How to Use   -- what each sheet is and the 3 formulas to try first
- Clean Data   -- all 20,000 rows as an Excel Table, with live formulas
                  for Price vs MMR (= sellingprice - mmr) and Vehicle Age
                  (= YEAR(saledate) - year), filters, frozen panes,
                  currency formatting and conditional formatting
- Summary      -- KPIs and top-10 / monthly / body tables, all built with
                  live Excel formulas (SUM, AVERAGE, MEDIAN, COUNTIF,
                  SUMIF, AVERAGEIF) pointing at Clean Data -- change a
                  price on Clean Data and Summary updates
- Dashboard    -- openpyxl charts (bar: revenue by make, pie: units by
                  body, line: revenue by month) pointing at Summary

No values in Summary are hard-coded: every KPI is a formula, so the
workbook is a working example of the Intermediate chapter, not a screenshot.
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE = Path(__file__).resolve().parents[1]
CLEAN = BASE / "data" / "cleaned" / "car_sales_clean.csv"
OUT = BASE / "outputs" / "car_sales_excel_report.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="1E3A5F")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FONT = Font(bold=True, size=14, color="1E3A5F")
MONEY = '"$"#,##0'
MONEY2 = '"$"#,##0.00'


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT


def main() -> None:
    df = pd.read_csv(CLEAN, parse_dates=["saledate"])
    n = len(df)
    last = n + 1  # last data row (row 1 = header)
    wb = Workbook()

    # ---------- How to Use ----------
    ws = wb.active
    ws.title = "How to Use"
    ws["A1"] = "US Car Sales — Automated Excel Report"
    ws["A1"].font = Font(bold=True, size=16, color="1E3A5F")
    lines = [
        "Built from the cleaned 20,000-row sample in data/cleaned/car_sales_clean.csv.",
        "",
        "Sheets:",
        "1. Clean Data — every sale, as an Excel Table. Filter it, sort it, change a price and watch Summary update.",
        "2. Summary — KPIs and tables built with live formulas (SUM, AVERAGE, MEDIAN, COUNTIF, SUMIF).",
        "3. Dashboard — charts that read from Summary. No hard-coded chart values.",
        "",
        "Try these three formulas first (they are already in the workbook):",
        "  Price vs MMR  = sellingprice - mmr   (Clean Data, column N)",
        "  Vehicle Age   = YEAR(saledate) - year (Clean Data, column O)",
        "  Total revenue = SUM('Clean Data'!L2:L20001)  (Summary, cell B3)",
        "",
        "Rebuild this file any time with:  python src/build_excel_report.py",
        "Full tutorial (Basics -> Intermediate -> Advanced -> AI): README.md",
    ]
    for i, line in enumerate(lines, start=3):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 110

    # ---------- Clean Data ----------
    cd = wb.create_sheet("Clean Data")
    cols = ["saledate", "sale_month", "year", "make", "model", "body",
            "transmission", "state", "condition", "odometer", "mmr",
            "sellingprice", "price_band"]
    headers = ["Sale Date", "Sale Month", "Vehicle Year", "Make", "Model",
               "Body", "Transmission", "State", "Condition", "Odometer",
               "MMR", "Selling Price", "Price Band",
               "Price vs MMR", "Vehicle Age"]
    cd.append(headers)
    style_header(cd, 1, len(headers))
    for r, row in enumerate(df.itertuples(index=False), start=2):
        d = row._asdict() if hasattr(row, "_asdict") else None
        vals = [df.iloc[r - 2]["saledate"].date(),
                df.iloc[r - 2]["sale_month"],
                int(df.iloc[r - 2]["year"]),
                df.iloc[r - 2]["make"], df.iloc[r - 2]["model"],
                df.iloc[r - 2]["body"], df.iloc[r - 2]["transmission"],
                df.iloc[r - 2]["state"],
                float(df.iloc[r - 2]["condition"]),
                float(df.iloc[r - 2]["odometer"]),
                int(df.iloc[r - 2]["mmr"]),
                int(df.iloc[r - 2]["sellingprice"]),
                df.iloc[r - 2]["price_band"],
                f"=L{r}-K{r}",      # Price vs MMR
                f"=YEAR(A{r})-C{r}"]  # Vehicle Age
        cd.append(vals)
    # formats
    for r in range(2, last + 1):
        cd.cell(row=r, column=1).number_format = "yyyy-mm-dd"
        cd.cell(row=r, column=10).number_format = "#,##0"
        cd.cell(row=r, column=11).number_format = MONEY
        cd.cell(row=r, column=12).number_format = MONEY
        cd.cell(row=r, column=14).number_format = MONEY
    widths = [12, 11, 12, 12, 14, 12, 13, 7, 10, 11, 11, 13, 11, 13, 12]
    for i, w in enumerate(widths, start=1):
        cd.column_dimensions[get_column_letter(i)].width = w
    cd.freeze_panes = "A2"
    cd.auto_filter.ref = f"A1:O{last}"
    tab = Table(displayName="CarSales", ref=f"A1:O{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    cd.add_table(tab)
    cd.conditional_formatting.add(f"L2:L{last}",
        ColorScaleRule(start_type="min", start_color="F8696B",
                       mid_type="percentile", mid_value=50, mid_color="FFEB84",
                       end_type="max", end_color="63BE7B"))
    cd.conditional_formatting.add(f"L2:L{last}",
        CellIsRule(operator="greaterThan", formula=["30000"],
                   fill=PatternFill("solid", fgColor="FCE4D6")))

    # ---------- Summary (all live formulas) ----------
    sm = wb.create_sheet("Summary")
    sm["A1"] = "US Car Sales — Summary (all values are live Excel formulas)"
    sm["A1"].font = TITLE_FONT
    kpis = [
        ("Units sold", f"=COUNTA('Clean Data'!A2:A{last})", "#,##0"),
        ("Total revenue", f"=SUM('Clean Data'!L2:L{last})", MONEY),
        ("Average price", f"=AVERAGE('Clean Data'!L2:L{last})", MONEY2),
        ("Median price", f"=MEDIAN('Clean Data'!L2:L{last})", MONEY),
        ("Cheapest sale", f"=MIN('Clean Data'!L2:L{last})", MONEY),
        ("Most expensive sale", f"=MAX('Clean Data'!L2:L{last})", MONEY),
        ("Average MMR", f"=AVERAGE('Clean Data'!K2:K{last})", MONEY2),
        ("Average price vs MMR", f"=AVERAGE('Clean Data'!N2:N{last})", MONEY2),
    ]
    sm["A2"] = "KPI"
    sm["B2"] = "Value"
    style_header(sm, 2, 2)
    for i, (label, formula, fmt) in enumerate(kpis, start=3):
        sm.cell(row=i, column=1, value=label)
        c = sm.cell(row=i, column=2, value=formula)
        c.number_format = fmt
    sm.column_dimensions["A"].width = 24
    sm.column_dimensions["B"].width = 20

    # Top 10 makes by revenue
    top_makes = (df.groupby("make")["sellingprice"].sum()
                   .sort_values(ascending=False).head(10).index.tolist())
    r0 = 13
    sm.cell(row=r0, column=1, value="Top 10 makes by revenue").font = TITLE_FONT
    for j, h in enumerate(["Make", "Units", "Revenue", "Average price"], start=1):
        sm.cell(row=r0 + 1, column=j, value=h)
    style_header(sm, r0 + 1, 4)
    for i, make in enumerate(top_makes):
        r = r0 + 2 + i
        sm.cell(row=r, column=1, value=make)
        sm.cell(row=r, column=2, value=f"=COUNTIF('Clean Data'!D2:D{last},A{r})")
        sm.cell(row=r, column=3, value=f"=SUMIF('Clean Data'!D2:D{last},A{r},'Clean Data'!L2:L{last})")
        sm.cell(row=r, column=3).number_format = MONEY
        sm.cell(row=r, column=4, value=f"=IF(B{r}=0,0,C{r}/B{r})")
        sm.cell(row=r, column=4).number_format = MONEY2
    makes_end = r0 + 11

    # Monthly
    months = sorted(df["sale_month"].unique().tolist())
    m0 = makes_end + 2
    sm.cell(row=m0, column=1, value="Sales by month").font = TITLE_FONT
    for j, h in enumerate(["Sale Month", "Units", "Revenue", "Average price"], start=1):
        sm.cell(row=m0 + 1, column=j, value=h)
    style_header(sm, m0 + 1, 4)
    for i, m in enumerate(months):
        r = m0 + 2 + i
        sm.cell(row=r, column=1, value=m)
        sm.cell(row=r, column=2, value=f"=COUNTIF('Clean Data'!B2:B{last},A{r})")
        sm.cell(row=r, column=3, value=f"=SUMIF('Clean Data'!B2:B{last},A{r},'Clean Data'!L2:L{last})")
        sm.cell(row=r, column=3).number_format = MONEY
        sm.cell(row=r, column=4, value=f"=IF(B{r}=0,0,C{r}/B{r})")
        sm.cell(row=r, column=4).number_format = MONEY2
    months_end = m0 + 1 + len(months)

    # Body types
    bodies = (df.groupby("body").size().sort_values(ascending=False).head(8).index.tolist())
    b0 = months_end + 2
    sm.cell(row=b0, column=1, value="Units and average price by body type (top 8)").font = TITLE_FONT
    for j, h in enumerate(["Body", "Units", "Revenue", "Average price"], start=1):
        sm.cell(row=b0 + 1, column=j, value=h)
    style_header(sm, b0 + 1, 4)
    for i, b in enumerate(bodies):
        r = b0 + 2 + i
        sm.cell(row=r, column=1, value=b)
        sm.cell(row=r, column=2, value=f"=COUNTIF('Clean Data'!F2:F{last},A{r})")
        sm.cell(row=r, column=3, value=f"=SUMIF('Clean Data'!F2:F{last},A{r},'Clean Data'!L2:L{last})")
        sm.cell(row=r, column=3).number_format = MONEY
        sm.cell(row=r, column=4, value=f"=AVERAGEIF('Clean Data'!F2:F{last},A{r},'Clean Data'!L2:L{last})")
        sm.cell(row=r, column=4).number_format = MONEY2
    body_end = b0 + 1 + len(bodies)
    sm.column_dimensions["C"].width = 20
    sm.column_dimensions["D"].width = 18

    # ---------- Dashboard ----------
    db = wb.create_sheet("Dashboard")
    db["A1"] = "US Car Sales — Dashboard"
    db["A1"].font = Font(bold=True, size=16, color="1E3A5F")
    db["A2"] = "Charts read live from Summary. Change a price on Clean Data and they update."
    # Bar: revenue by make (Summary rows r0+2 .. r0+11, cols A and C)
    bar = BarChart()
    bar.type = "col"
    bar.title = "Revenue by make (top 10)"
    bar.y_axis.title = "Revenue ($)"
    bar.x_axis.title = "Make"
    bar.style = 10
    bar.height = 8
    bar.width = 16
    data = Reference(sm, min_col=3, min_row=r0 + 1, max_row=r0 + 11)
    cats = Reference(sm, min_col=1, min_row=r0 + 2, max_row=r0 + 11)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.shape = 4
    db.add_chart(bar, "A4")
    # Pie: units by body
    pie = PieChart()
    pie.title = "Units by body type (top 8)"
    pie.style = 10
    pie.height = 8
    pie.width = 14
    data = Reference(sm, min_col=2, min_row=b0 + 1, max_row=body_end)
    cats = Reference(sm, min_col=1, min_row=b0 + 2, max_row=body_end)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats)
    db.add_chart(pie, "A20")
    # Line: revenue by month
    line = LineChart()
    line.title = "Revenue by sale month"
    line.y_axis.title = "Revenue ($)"
    line.style = 10
    line.height = 8
    line.width = 16
    data = Reference(sm, min_col=3, min_row=m0 + 1, max_row=months_end)
    cats = Reference(sm, min_col=1, min_row=m0 + 2, max_row=months_end)
    line.add_data(data, titles_from_data=True)
    line.set_categories(cats)
    db.add_chart(line, "A36")

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Wrote {OUT} ({n:,} rows, sheets: {wb.sheetnames})")


if __name__ == "__main__":
    main()
