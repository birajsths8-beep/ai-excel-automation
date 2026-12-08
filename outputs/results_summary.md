# Results summary — US car sales (cleaned sample)

Source: https://raw.githubusercontent.com/ccfd/courses_data/refs/heads/stat1/cars.csv
(full file 402,928 rows; this sample is a reproducible 20,000-row random
sample, random_state=42, after dropping 7,231 rows with a missing make/model
in the full file. No licence is stated in the source repo.)

## Sample
- Rows: 20,000
- Sale dates: 2014-12-16 to 2015-03-11
- Vehicle years: 1984–2015 (median 2011)
- Makes: 45 | Models: 622 | States: 36
- Median odometer: 53,558 miles | Median vehicle age: 3 years

## Money
- Total revenue: $266,430,476
- Average price: $13,321.52 | Median price: $12,000
- Cheapest sale: $100 | Most expensive: $159,000
- Average price vs MMR (market value): $-132.29
  (mean MMR $13,453.81)

## Sales by month
| Sale month | Units | Revenue | Average price |
|---|---|---|---|
| 2014-12 | 2,647 | $29,097,126 | $10,992.49 |
| 2015-01 | 7,014 | $95,522,961 | $13,618.90 |
| 2015-02 | 8,062 | $110,608,084 | $13,719.68 |
| 2015-03 | 2,277 | $31,202,305 | $13,703.25 |

Note: sale dates cover only 16 Dec 2014 – 11 Mar 2015, so December and March
are partial months. There is no year-over-year comparison to make -- see the
README / Power BI guide, which uses month-over-month instead.

## Top 10 makes by revenue
| Make | Units | Revenue |
|---|---|---|
| Ford | 3,392 | $47,596,602 |
| Chevrolet | 2,251 | $26,338,932 |
| Nissan | 1,928 | $22,594,481 |
| Toyota | 1,452 | $17,553,604 |
| BMW | 764 | $15,983,275 |
| Mercedes-Benz | 591 | $12,026,378 |
| Dodge | 1,100 | $11,999,575 |
| Honda | 1,103 | $11,807,450 |
| Infiniti | 573 | $11,654,752 |
| Lexus | 457 | $9,220,800 |

## Top 5 make-models by revenue
| Make Model | Revenue |
|---|---|
| Ford F-150 | $8,885,900 |
| Nissan Altima | $8,536,177 |
| Ford Escape | $6,059,100 |
| Ford Fusion | $5,344,250 |
| Infiniti G Sedan | $5,341,651 |

## Body types (top 3 by units)
| Body | Units | Average price |
|---|---|---|
| Sedan | 8,813 | $11,487 |
| SUV | 5,147 | $15,616 |
| Minivan | 960 | $11,504 |