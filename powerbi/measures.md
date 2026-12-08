# Power BI DAX measures — what each one does

Paste these from `measures.dax` (Modeling → New measure, one at a time).
Table name in the file is **`Car Sales`** — rename the loaded
`car_sales_clean` table to that first. Column names match
`car_sales_clean.csv` exactly.

| Measure | What it answers | Verified value (20,000-row sample) |
|---|---|---|
| Total Revenue | How much did we sell? | $266,430,476 |
| Units Sold | How many cars? | 20,000 |
| Average Price | Mean selling price | $13,321.52 |
| Median Price | Typical sale (outlier-proof) | $12,000 |
| Average MMR | Mean market value | $13,453.81 |
| Price vs MMR | Did we sell above/below market? | −$132.29 |
| Avg Odometer (miles) | Typical mileage (mean) | 69,676 |
| Avg Vehicle Age (years) | Typical age of cars sold (mean) | 4.98 |
| Revenue Share % | Each make's share of revenue | Ford 17.9% |
| Monthly Revenue | Revenue in the selected month | Feb 2015: $110,608,084 |
| Previous Month Revenue | Revenue the month before | For Feb 2015: $95,522,961 |
| MoM Revenue Change | $ change vs last month | Feb vs Jan: +$15,085,123 |
| MoM Revenue Change % | % change vs last month | Feb vs Jan: +15.8% |
| Top Make Revenue | Revenue of the best-selling make | Ford: $47,596,602 |

## Why there is no YoY measure

Sale dates run **16 Dec 2014 – 11 Mar 2015 only**. There is no 2013/2014
full year to compare against, and December and March are partial months
(Dec: 2,647 units, Mar: 2,277 units, vs Jan: 7,014 and Feb: 8,062).
A YoY measure here would be invented. Use MoM instead, and always say
in the dashboard subtitle that Dec/Mar are partial months.

## How to check a measure

1. Add a Card visual, drop in `Total Revenue` — it must read **$266,430,476**.
2. Add a Card for `Units Sold` — it must read **20,000**.
3. If either is different, you loaded the wrong file or a filtered copy:
   re-import `powerbi/car_sales_clean.csv` and check the row count in
   Power Query (Data view, bottom-left: 20,000 rows).
