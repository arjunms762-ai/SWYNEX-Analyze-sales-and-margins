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
| File | What it is |
|---|---|
| `retail-sales-raw.csv` | The input data, unchanged |
| `retail-analysis.xlsx` | The output: findings, tables, charts, checks, test cases and assumptions |
| `validation-completed.csv` | Test cases with expected and observed results |


## Steps from input to output
1. The input rows are in the `Raw` tab.
2. The `Rows` tab marks each row as valid or gives the reason it was left out, using formulas.
3. The summary tabs add up the valid rows with `SUMIFS`.
4. The `Reconciliation` tab checks that the totals match.

To check it, open the workbook in Excel or LibreOffice. The test cases were run with a Python script that is not uploaded here.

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
- Written findings are fixed text. If rows are added, they need to be updated.
- Tested with LibreOffice, not Microsoft Excel.

## Tools
Tool	Used for
Excel workbook formulas (such as SUMIFS)	Cleaning checks and totals
Python (openpyxl, pandas)	Building the workbook and testing the results
LibreOffice	Recalculating and checking the workbook
