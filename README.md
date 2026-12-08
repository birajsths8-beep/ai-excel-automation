# AI Excel Automation — from Basic Excel to Advanced Excel Reports

**Learn to automate data work in Excel with AI — on real US car sales data.**
From opening a CSV for the first time, to formulas and PivotTables, to a
fully automated Excel report built with Python, to a Power BI dashboard.

No API key needed. No paid AI needed. Every number in this tutorial was
verified by running the code in this repo.

![Revenue by make](outputs/revenue_by_make.png)

## The dataset — real, public, US car sales

| | |
|---|---|
| **Source** | https://raw.githubusercontent.com/ccfd/courses_data/refs/heads/stat1/cars.csv |
| **What it is** | US wholesale / auction car sales, used in the `ccfd/courses_data` statistics course |
| **Licence** | **None stated in the source repo** — used here for teaching only; check the source before commercial use |
| **Full file** | 402,928 rows, 15 columns, 44 MB |
| **Sale dates** | 16 Dec 2014 – 11 Mar 2015 |
| **Vehicle years** | 1982–2015 (median 2011) |
| **Columns** | year, make, model, body, transmission, vin, state, condition, odometer, color, interior, mmr, sellingprice, saledate |

`mmr` is the Manheim Market Report value — roughly, what the car was
worth on the wholesale market. `sellingprice` is what it actually sold for.

### Why a sample?

402,928 rows is too big for a readable Excel workbook, so the Excel
report, the charts and the Power BI starter data all use a **reproducible
20,000-row random sample** (`random_state=42`) of the cleaned file.
`src/clean_data.py --full` cleans the whole file if you want it.

### Verified results (20,000-row sample)

| | |
|---|---|
| Rows | 20,000 |
| Sale dates | 2014-12-16 to 2015-03-11 |
| Total revenue | **$266,430,476** |
| Average price | **$13,321.52** |
| Median price | **$12,000** |
| Cheapest / most expensive sale | $100 / $159,000 |
| Makes / models / states | 45 / 622 / 36 |
| Top make by revenue | Ford — $47,596,602 (3,392 cars, 17.9% of revenue) |
| Top make-model by revenue | Ford F-150 — $8,885,900 |
| Median odometer / vehicle age | 53,558 miles / 3 years |

Sales by month (sample):

| Sale month | Units | Revenue | Average price |
|---|---|---|---|
| 2014-12 | 2,647 | $29,097,126 | $10,992.49 |
| 2015-01 | 7,014 | $95,522,961 | $13,618.90 |
| 2015-02 | 8,062 | $110,608,084 | $13,719.68 |
| 2015-03 | 2,277 | $31,202,305 | $13,703.25 |

December and March are **partial months** (sales start 16 Dec and end
11 Mar). February is the biggest full month. Full numbers, including top
makes and body types, are in [outputs/results_summary.md](outputs/results_summary.md).

## Setup

```bash
pip install -r requirements.txt
python src/download_data.py     # downloads the 44 MB raw file to data/raw/
python src/clean_data.py        # builds the 20,000-row cleaned sample
python src/build_charts.py      # PNG charts + outputs/results_summary.md
python src/build_excel_report.py  # outputs/car_sales_excel_report.xlsx
python src/build_powerbi_preview.py  # powerbi/dashboard_preview.png
```

Python 3.10+, pandas, numpy, matplotlib, openpyxl. Nothing else.

## What each file does

```
ai-excel-automation/
├── README.md                      # this tutorial
├── requirements.txt
├── .gitignore                     # data/raw/ (44 MB) is downloaded, not committed
├── src/
│   ├── download_data.py           # downloads the public CSV
│   ├── clean_data.py              # cleaning rules + 20,000-row sample (seed 42)
│   ├── build_charts.py            # matplotlib charts + results_summary.md
│   ├── build_excel_report.py      # openpyxl automated .xlsx report
│   └── build_powerbi_preview.py   # dashboard preview PNG (matplotlib)
├── data/
│   ├── raw/us_car_sales.csv       # downloaded, git-ignored
│   └── cleaned/
│       ├── car_sales_clean.csv    # 20,000 rows — the file to open in Excel / Power BI
│       └── sample_1000.csv        # first 1,000 rows, for quick practice
├── outputs/
│   ├── car_sales_excel_report.xlsx
│   ├── results_summary.md
│   ├── revenue_by_make.png
│   ├── units_by_month.png
│   └── avg_price_by_body.png
└── powerbi/
    ├── car_sales_clean.csv        # same cleaned sample, ready to load
    ├── measures.dax               # DAX measures (Total Revenue, MoM, …)
    ├── measures.md                # what each measure does + verified values
    └── dashboard_preview.png      # preview of the dashboard to build
```

---

# Chapter 1 — Basics: get the data into Excel and clean it

Open `data/cleaned/car_sales_clean.csv` in Excel (File → Open, or
double-click it). Before any formula, the data has to be trustworthy.
The raw file needed real cleaning — here is what was wrong, and the
Excel way to fix each one.

## 1.1 Import: Text to Columns and dates

`saledate` arrives as text like `2014-12-16 12:00:00`. In Excel:

1. Select the date column → Data → **Text to Columns** → Delimited → Next.
2. Split on the space, keep the date part, discard the time part.
3. Select the date column → Data → Text to Columns → Date: YMD, or use
   `=DATEVALUE(LEFT(A2,10))` and format as `yyyy-mm-dd`.

Rule: **never analyse a date that Excel stores as text** — sorting and
PivotTables will treat `2015-02` and `2015-10` alphabetically, not
chronologically. `src/clean_data.py` does this with
`pd.to_datetime(df["saledate"])`.

## 1.2 Flash Fill: split and standardise text

The raw `make` column mixes cases. Flash Fill (Ctrl+E) learns a pattern
from one example:

| Raw | Type the correction once, press Ctrl+E |
|---|---|
| `ford` | `Ford` |
| `BMW` | `BMW` |
| `mercedes-benz` | `Mercedes-Benz` |

In this project the same step is done in code
(`.str.strip().str.title()`, with `BMW` / `SUV` restored afterwards —
title-case alone turns them into `Bmw` / `Suv`).

## 1.3 Remove Duplicates and TRIM

- Select the range → Data → **Remove Duplicates**. The cleaned file had
  exact duplicates removed; the raw file also had 7,231 rows with a
  missing make or model, which were dropped — a sale with no make cannot
  be grouped by brand, and that decision is written down in
  `src/clean_data.py` so anyone can reproduce it.
- `=TRIM(A2)` removes leading/trailing spaces; `=CLEAN(A2)` removes
  non-printing characters. Always TRIM text before a VLOOKUP/XLOOKUP,
  or `"Ford "` will never match `"Ford"`.

## 1.4 Fill the blanks — don't just delete them

44,193 rows in the full file (2,202 in the sample) have no transmission.
Deleting them would throw away 11% of the sales. The cleaning rule here:

- `transmission` blank → `"Unknown"` (keeps the sale, labels the gap)
- `odometer` blank (134 rows) → median odometer
- `body` / `color` blank → `"Unknown"`

In Excel: select the column → Find & Select → Go To Special → Blanks →
type `Unknown` → Ctrl+Enter. In the report, `Unknown` transmission is
visible in the data, not hidden — that is the honest version.

**Your Chapter 1 checklist:** dates are real dates, no leading/trailing
spaces, no duplicate rows, every blank is either filled with a labelled
value or documented as dropped, and the row count is known (20,000).

---

# Chapter 2 — Intermediate: formulas, lookups, PivotTables

All of these formulas are already live in
`outputs/car_sales_excel_report.xlsx` (Summary sheet). Open it, click a
cell, and read the formula bar.

## 2.1 The five formulas that answer most questions

Assuming `Clean Data` has selling price in column L and make in column D:

```excel
=SUM('Clean Data'!L2:L20001)                          Total revenue → $266,430,476
=AVERAGE('Clean Data'!L2:L20001)                      Average price → $13,321.52
=MEDIAN('Clean Data'!L2:L20001)                       Median price  → $12,000
=COUNTIF('Clean Data'!D2:D20001,"Ford")               Ford units    → 3,392
=SUMIF('Clean Data'!D2:D20001,"Ford",'Clean Data'!L2:L20001)
                                                      Ford revenue  → $47,596,602
```

## 2.2 IF, SUMIFS and AVERAGEIF — answer with conditions

```excel
=IF(L2>K2,"Above market","Below market")              Price vs MMR, row by row
=SUMIFS(L:L, D:D, "Ford", F:F, "SUV")                 Ford SUV revenue
=AVERAGEIF(F:F, "Sedan", L:L)                         Average Sedan price → $11,487
=COUNTIFS(B:B, "2015-02", D:D, "Toyota")              Toyota sales in Feb 2015
```

Rule of thumb: `SUMIF` for one condition, `SUMIFS` for two or more.
`AVERAGE` is dragged around by the $159,000 sale; `MEDIAN` ($12,000)
is the better "typical sale" — teach both, and say which you used.

## 2.3 XLOOKUP (and VLOOKUP, if your Excel is older)

Add a price band without re-typing it. With a small lookup table
(`$5k` thresholds in `Q:R`), or with the band already in column M:

```excel
=XLOOKUP(L2, $Q$2:$Q$6, $R$2:$R$6, "Over $20k")      Price band from a threshold table
=VLOOKUP(L2, $Q$2:$R$6, 2, TRUE)                     Same, approximate match (older Excel)
```

If XLOOKUP returns `#N/A`, the first thing to check is TRIM / case —
see Chapter 1.3 — not the formula.

## 2.4 PivotTables — the fastest way to the answer

1. Click anywhere in Clean Data → Insert → **PivotTable** → New Worksheet.
2. Rows: `make`. Values: `sellingprice` → Sum, then add it again → Average.
3. Sort the Sum column descending. Ford is on top ($47,596,602).
4. Add `sale_month` to Columns: now you have the monthly table from
   the Results section, in about a minute.
5. Add `state` to Filters: pick `FL` (2,945 cars in the sample) and the
   whole table re-filters.

**PivotTable habits that save you later:** always use the Excel Table
(`Clean Data` is a real Table named `CarSales`) as the source, so new
rows are included; always use "Sum of sellingprice", never "Count of
sellingprice", unless you mean it; refresh with Alt+F5 after the data
changes.

## 2.5 Charts and conditional formatting

- **Bar chart:** revenue by make (top 10) — see `outputs/revenue_by_make.png`.
- **Line chart:** units by month — February is the peak
  (8,062 units); December and March are partial months, so say so on
  the chart title, don't let the dip look like a collapse.
- **Conditional formatting:** Clean Data → column L (Selling Price) →
  Home → Conditional Formatting → Color Scales. The $159,000 sale
  lights up immediately — that is how you spot outliers before you
  present an average.

![Units by month](outputs/units_by_month.png)

---

# Chapter 3 — Advanced: automate the report with Python + openpyxl

Doing Chapter 2 by hand once is learning. Doing it every week by hand
is a job a script should do. `src/build_excel_report.py` rebuilds the
whole report — data, formulas, formatting, charts — in about 20 seconds.

```bash
python src/build_excel_report.py
# Wrote outputs/car_sales_excel_report.xlsx (20,000 rows, ...)
```

## What the script builds

| Sheet | Contents |
|---|---|
| How to Use | What each sheet is, and the 3 formulas to try first |
| Clean Data | All 20,000 rows as an Excel Table (`CarSales`), filters, frozen panes, currency formats, colour-scale + highlight conditional formatting, and two **live formula columns**: `Price vs MMR = sellingprice − mmr` and `Vehicle Age = YEAR(saledate) − year` |
| Summary | KPIs and top-10 / monthly / body tables — **every value is a live Excel formula** (`SUM`, `AVERAGE`, `MEDIAN`, `COUNTIF`, `SUMIF`, `AVERAGEIF`) pointing at Clean Data |
| Dashboard | Bar chart (revenue by make), pie chart (units by body), line chart (revenue by month), all reading from Summary |

## Why formulas, not pasted values?

Because a report with pasted values is a screenshot. Change one price
on Clean Data and Summary and Dashboard update — that is the test that
the automation actually works. Try it: change any `sellingprice` on
Clean Data, then check Summary → Total revenue.

## How to extend it (your next steps)

1. **New month of data:** drop the new CSV in `data/raw/`, re-run
   `clean_data.py` + `build_excel_report.py`. The formulas use fixed
   ranges (`L2:L20001`) for the sample; for a changing row count, point
   them at the Table columns (`CarSales[sellingprice]`) instead.
2. **New KPI:** add one row to the `kpis` list in `build_excel_report.py`
   — label, formula, number format — and it appears on Summary.
3. **New chart:** copy the BarChart block on the Dashboard sheet and
   point its `Reference` at the new Summary table.

---

# Chapter 4 — AI in Excel: what to ask it, and what to check

This chapter is a **taught method with prompt examples**, not a live AI
integration. Nothing in this repo calls a paid API, and the core report
runs with no API key. The prompts below work in Microsoft Copilot in
Excel, ChatGPT, Claude, or any spreadsheet assistant — paste the prompt,
paste the answer into Excel, then verify it (see 4.4).

## 4.1 Prompt template: generate a formula

> "I have an Excel Table named CarSales with columns Sale Date (A),
> Make (D), Body (F), and Selling Price (L), rows 2 to 20001.
> Write a formula that returns total revenue for Ford SUVs sold in
> February 2015. Explain each part. Do not invent column letters."

Expected answer shape: `=SUMIFS(L:L, D:D, "Ford", F:F, "SUV", B:B, "2015-02")`.
If the AI invents a column, a function your Excel version doesn't have,
or a range that doesn't match your sheet — that is a wrong answer, not a
clever one. Check the letters against your actual sheet first.

## 4.2 Prompt template: cleaning rules

> "Here are the first 5 rows of my car sales CSV [paste them].
> List every data-quality problem you can see, one per line, with the
> Excel fix for each (formula, menu path, or Power Query step). Do not
> change any values yourself — only list the problems and the fixes."

Use this before you clean, not after. Compare its list with the rules
in `src/clean_data.py` — missing make/model, blank transmission, text
dates, mixed case. Anything it flags that isn't actually in the data is
a hallucination; anything real that it missed is a reminder that AI
doesn't replace looking at the data.

## 4.3 Prompt template: draft the narrative (then verify every number)

> "Using only these verified numbers [paste the Results table above],
> write a 3-bullet insight summary for a sales manager: which make leads,
> which month was strongest, and one caution about the data.
> Do not add any number that is not in the table I gave you."

Correct output for this dataset sounds like: Ford leads revenue at
$47.6M; February was the strongest full month (8,062 units,
$110.6M); December and March are partial months, so don't compare them
directly with January/February. If the AI writes "sales grew 20% in
March", it invented a trend from a partial month — delete that sentence.

## 4.4 The verification checklist — AI does not get to skip this

Before any AI-written formula, insight, or chart goes to a manager:

- [ ] **Formulas:** paste it, click the cell, read the formula bar.
  Does it point at the right columns and rows? Does it return the
  verified value (e.g. Total revenue = $266,430,476)?
- [ ] **Totals:** SUM the parts. Top-10 makes + all other makes must
  equal Total revenue. If they don't, a filter or a range is wrong.
- [ ] **Dates:** is the AI treating `2015-02` as a month, and did it
  notice Dec/Mar are partial? If not, its trend is wrong.
- [ ] **No invented numbers:** every number in an AI draft must trace to
  a cell, a PivotTable, or `outputs/results_summary.md`. A plausible
  number with no source is a made-up number.
- [ ] **Outliers:** did it mention the $100 and $159,000 sales, or did
  it quietly average them away? The median ($12,000) exists for a reason.

## 4.5 What AI should NOT be trusted with

- **Totals and money.** Always recompute in Excel; never copy a total
  from a chat answer into a report.
- **YoY / growth claims on this dataset.** There is no prior year here
  (see Limitations). An AI that gives you a YoY % for these sales is
  inventing it.
- **Your raw data.** Don't paste VINs, customer data, or anything
  non-public into a public AI tool. This dataset is public; your work
  data usually isn't.
- **The final decision.** AI can draft the insight; you decide whether
  "Ford leads" is the story, or whether the real story is that Sedans
  are 44.1% of units but only ~$11,487 on average while SUVs average
  $15,616.

---

# Power BI dashboard

There is **no `.pbix` file in this repo, and none is claimed**. A `.pbix`
is a binary Power BI file — it can only be made honestly in Power BI
Desktop. This repo gives you everything needed to build it in about
20 minutes, plus a preview of what it looks like.

![Power BI dashboard preview](powerbi/dashboard_preview.png)
*Preview built with matplotlib from the same cleaned sample — the real
dashboard is built in Power BI Desktop by following the guide below.*

## Build it (Power BI Desktop, free)

1. **Get Data → Text/CSV** → `powerbi/car_sales_clean.csv` (20,000 rows).
   Rename the table to **`Car Sales`** (right-click → Rename).
2. **Data model:** one table is enough for this dashboard. Set
   `saledate` to Date type, `sellingprice` / `mmr` / `odometer` to
   Whole Number / Currency as shown, `sale_month` to Text (so
   `2014-12` sorts correctly — it is already `YYYY-MM`).
3. **Measures:** Modeling → New measure, paste each measure from
   [`powerbi/measures.dax`](powerbi/measures.dax). What each one does
   and its verified value is in
   [`powerbi/measures.md`](powerbi/measures.md).
4. **Visuals (one page, left to right, top to bottom):**
   - Row 1 — three **Card** visuals: `Total Revenue` ($266,430,476),
     `Units Sold` (20,000), `Average Price` ($13,321.52).
   - Row 2 — **Bar chart**: Make on the axis, `Total Revenue` as values,
     sorted descending (Ford on top). **Line chart**: `sale_month` on the
     axis, `Units Sold` as values (Feb peak, Dec/Mar partial — add that
     note as a text box).
   - Row 3 — **Donut chart**: `body` with `Units Sold` (Sedan 44.1%,
     SUV 25.7%). **Bar chart**: `state` with `Total Revenue` (FL and CA lead).
   - **Slicers** (top or left): `make`, `body`, `sale_month`, `state`.
     Slicing to `Ford` should show $47,596,602 revenue — if it doesn't,
     a measure is pointing at the wrong table.
5. **Check:** cards must read $266,430,476 / 20,000 / $13,321.52 with
   no slicer selected. Save as `car_sales_dashboard.pbix` in
   `powerbi/` — a real `.pbix` built in Power BI Desktop is yours to share.

## Why no YoY in Power BI either

Same reason as in Excel: sale dates cover 16 Dec 2014 – 11 Mar 2015.
Use the `MoM Revenue Change %` measure instead (Feb vs Jan: **+15.8%**,
+$15,085,123). A YoY visual on this data would be a fabrication.

---

## Limitations — read before you reuse this

- **Sample, not the full file.** All headline numbers are for the
  20,000-row sample (`random_state=42`). The full file (402,928 rows)
  totals $5,307,263,887 at a $13,171.74 mean — close, but not identical.
  Quote the sample numbers only when you say "sample".
- **Partial months.** Dec 2014 (from the 16th) and Mar 2015 (to the 11th)
  are not comparable with full months. Never present them as a trend.
- **No YoY.** Only ~3 months of sale dates exist. Any YoY claim is invented.
- **Outliers kept, not hidden.** Cheapest sale $100, most expensive
  $159,000 (sample; $230,000 in the full file). They are real rows in the
  source; the median is reported alongside the mean for that reason.
- **Licence unknown.** No licence is stated in the source repo. Teaching
  use only; verify before commercial use.
- **MMR is a market estimate**, not a price the seller set — "Price vs MMR"
  (−$132.29 on average in the sample) is a guide, not a profit figure.

## Reproduce everything

```bash
python src/download_data.py && python src/clean_data.py \
  && python src/build_charts.py && python src/build_excel_report.py \
  && python src/build_powerbi_preview.py
```

Then open `outputs/car_sales_excel_report.xlsx`, check Summary →
Total revenue against $266,430,476, and open
`outputs/results_summary.md` for the full verified numbers.
