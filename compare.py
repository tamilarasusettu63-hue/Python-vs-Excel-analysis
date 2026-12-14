"""Reads the Excel results and the Python results and checks that they match."""
import pandas as pd
from openpyxl import load_workbook

py = pd.read_csv("python_results.csv", index_col="metric")["python"]
s = load_workbook("excel_analysis.xlsx", data_only=True)["Summary"]
xl = {"Total sales": s["B1"].value, "Orders": s["B2"].value, "Average order": s["B3"].value}
for r in range(6, 10): xl[f"Region | {s[f'A{r}'].value}"] = s[f"B{r}"].value
for r in range(12, 17): xl[f"Product | {s[f'A{r}'].value}"] = s[f"B{r}"].value
for r in range(19, 25): xl[f"Month | {s[f'A{r}'].value.month}"] = s[f"B{r}"].value
for r in range(27, 30): xl[f"Avg order | {s[f'A{r}'].value}"] = s[f"B{r}"].value

out = pd.DataFrame({"python": py, "excel": pd.Series(xl)})
out["match"] = (out.python - out.excel).abs() < 0.01
out.round(2).to_csv("comparison.csv", index_label="metric")
print(out.round(2).to_string())
print(f"\n{out.match.sum()} of {len(out)} checks match")
