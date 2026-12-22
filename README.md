# Sales and margin analysis (Retail profitability, simulated)

This is my internship practice task. The data is made up, not from a real company. I looked at sales, profit and margin from January to May 2026.

## What the numbers show
| Net sales | Gross profit | Gross margin | Return rate |
|---|---|---|---|
| 699,180.00 | 244,662.88 | 35.0% | 8.1% |

These come from 483 valid transactions.

- March sold the most (150,400.00) but had the lowest margin (33.1%).
- Home sold the most and made the most profit. Office had the lowest margin (33.9%).
- South was the weakest region, with the lowest sales and margin and the most returns (9.7%).

## Files
| Path | Content |
|---|---|
| `input/` | Supplied CSV and data dictionary, unchanged |
| `output/retail-analysis.xlsx` | Findings, Analysis (month x region x category), Month_Category, Breakdowns and charts, Reconciliation, Validation, Rows, Raw, Assumptions |
| `scripts/build.py` | Builds the workbook from the raw CSV |
| `tests/` | Test runner and synthetic test inputs |
| `evidence/` | Observed test results and log |

## Reproduce
Needs Python 3, `pip install openpyxl pandas`, and LibreOffice. Run in this order:

    python scripts/build.py input/retail-sales-raw.csv output/retail-analysis.xlsx
    python tests/run_tests.py

The second command tests the workbook, writes `evidence/`, and adds the Validation tab. Open and save in Excel or LibreOffice to store calculated values.

## Workflow (original to output)
Raw CSV (525 rows) -> `Raw` tab -> `Rows` tab (cleaning status and row amounts, by formula) -> summary tables (`SUMIFS`) -> reconciliation and tests.

| Row status | Rows |
|---|---|
| Valid | 483 |
| Exact duplicate (first copy kept) | 25 |
| Invalid date | 10 |
| Missing unit_price | 7 |

## How I handled the data
- There was no cleaned file from Task 01, so the data is cleaned again here.
- Category names had extra spaces and different capital letters, so they are made the same.
- Rows with no price or a bad date are left out. I did not want to guess the values.
- Because of this, bad-date rows are also missing from the region and category totals.
- Returned orders are not counted in sales or cost. They are counted in the return rate.

## Limitations
- Five months of data: no seasonality or year-on-year view.
- No currency, tax, discounts, shipping, overheads or return-handling cost.
- 8 non-returned rows with invalid dates (17,360.00 of sales) are left out.
- Month x region x category groups are small, so their ratios are unstable.
- Written findings are fixed text. After adding rows, rerun the build.
- Tested with LibreOffice, not Microsoft Excel.

## Tools
Python (openpyxl, pandas), LibreOffice. I used Claude (AI) to help prepare this work.
