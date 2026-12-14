"""Builds the Excel version: Data sheet + Summary sheet made only of formulas."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

df = pd.read_csv("sales.csv", parse_dates=["order_date"])
wb = Workbook(); data = wb.active; data.title = "Data"
data.append(list(df.columns))
for r in df.itertuples(index=False):
    data.append([r.order_id, r.order_date.to_pydatetime(), r.region, r.product, r.category, r.quantity, r.amount])
for c in data["B"][1:]: c.number_format = "yyyy-mm-dd"
last = len(df) + 1
G, B, C, D, E = (f"Data!${x}$2:${x}${last}" for x in "GBCDE")

s = wb.create_sheet("Summary")
s["A1"], s["B1"] = "Total sales", f"=SUM({G})"
s["A2"], s["B2"] = "Orders", f"=COUNTA(Data!$A$2:$A${last})"
s["A3"], s["B3"] = "Average order", "=B1/B2"
s["A5"], s["B5"] = "Region", "Sales"
for i, x in enumerate(["East", "North", "South", "West"], 6): s[f"A{i}"], s[f"B{i}"] = x, f"=SUMIFS({G},{C},A{i})"
s["A11"], s["B11"] = "Product", "Sales"
for i, x in enumerate(["Bag", "Bottle", "Headphones", "Notebook", "Pen"], 12): s[f"A{i}"], s[f"B{i}"] = x, f"=SUMIFS({G},{D},A{i})"
s["A18"], s["B18"] = "Month", "Sales"
import datetime
for i in range(6):
    r = 19 + i; s[f"A{r}"] = datetime.datetime(2026, i + 1, 1); s[f"A{r}"].number_format = "mmm"
    s[f"B{r}"] = f'=SUMIFS({G},{B},">="&A{r},{B},"<"&EDATE(A{r},1))'
s["A26"], s["B26"] = "Category", "Average order"
for i, x in enumerate(["Accessories", "Electronics", "Stationery"], 27): s[f"A{i}"], s[f"B{i}"] = x, f"=AVERAGEIFS({G},{E},A{i})"
for w in wb:
    for row in w:
        for c in row: c.font = Font(name="Arial", bold=(c.row == 1 and w.title == "Data") or c.value in ("Region","Product","Month","Category"))
    for k in "ABCDEFG": w.column_dimensions[k].width = 16
for r in (3, *range(27, 30)): s[f"B{r}"].number_format = "#,##0.00"
for r in (1, *range(6, 10), *range(12, 17), *range(19, 25)): s[f"B{r}"].number_format = "#,##0"
wb.save("excel_analysis.xlsx")
