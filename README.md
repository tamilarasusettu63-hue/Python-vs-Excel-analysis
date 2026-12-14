# Python vs Excel analysis

## What I did
Answered the same 5 business questions on the same sales data (2,000 orders) in both Excel (formulas: SUM, COUNTA, SUMIFS, AVERAGEIFS) and Python (pandas), then compared the answers with a script. All 21 results matched. I wrote an executive summary with the answer first (BLUF).

## Files
- `sales.csv` the data (sample)
- `excel_analysis.xlsx` Excel version (Data and Summary sheets)
- `analysis.py` Python version, `build_excel.py` builds the workbook, `compare.py` checks both
- `comparison.csv`, `comparison-output.txt` the 21 checks
- `region-chart.png` the chart
- `executive-summary.md` the summary for decision makers
- `screenshots/` my screenshots

## How to run
`pip install -r requirements.txt` then `python analysis.py`, `python build_excel.py`, `python compare.py`.

## Choices I made
(explain in your own words: why the same questions in both tools, why compare.py, why the answer comes first in the summary)

## One thing I would do differently
(write one thing in your own words)
