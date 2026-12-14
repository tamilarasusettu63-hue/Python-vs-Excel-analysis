# Python vs Excel: same analysis, two tools

**Bottom line:** Python and Excel gave identical answers on all 21 checks (see `comparison.csv`), so the choice is about how you work, not about accuracy. Use **Excel** for quick, one-off looks at a few thousand rows. Use **Python** when the analysis must be repeated, automated or run on large files.

## What the data says (sample sales, Jan to Jun 2026)
- Total sales: Rs 25.19 lakh from 2,000 orders (average order Rs 1,260).
- Headphones bring Rs 14.80 lakh, which is 58.7% of sales from one product.
- North is the top region (Rs 7.78 lakh, 30.9%).
- Monthly sales were about Rs 4.7 lakh in Jan and Feb, fell to Rs 3.4 lakh in May, and recovered to Rs 4.1 lakh in June.

![Sales by region](region-chart.png)

## Python vs Excel for this task
| | Excel | Python (pandas) |
|---|---|---|
| Answers | 21 of 21 match | 21 of 21 match |
| Best for | Quick exploration, sharing with non-coders | Repeating, automating, large data |
| Repeat with new data | Copy formulas or refresh by hand | Run the same script again |
| Checking the work | Click into each formula | Read the code, use version control |
| Size limit | About 1 million rows per sheet | Limited by computer memory |
| Run time here | (my time: ___ minutes to build) | 0.03 seconds to run, plus (my time: ___ minutes to write) |

Fill in the two blanks with your own time before you submit.

## Limitations
- Sample data created for practice.
- Only 5 types of calculation were compared. Pivot tables, Power Query and charts were not tested.
- The run time is for a small file (2,000 rows). Building time depends on the person's skill in each tool.

## Recommendations and next steps
1. For one-off questions on small files, start in Excel.
2. For any report that is repeated every week or month, move it to Python (or Power Query).
3. Keep one small check like `compare.py` when moving work between tools, so the results can be trusted.
4. Next: test both tools on a file with 1 million rows.
