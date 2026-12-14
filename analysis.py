"""Python version of the analysis. Same questions as the Excel Summary sheet."""
import time, pandas as pd
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt

start = time.perf_counter()
df = pd.read_csv("sales.csv", parse_dates=["order_date"])

res = {}
res["Total sales"] = df.amount.sum()
res["Orders"] = len(df)
res["Average order"] = df.amount.mean()
for k, v in df.groupby("region").amount.sum().items(): res[f"Region | {k}"] = v
for k, v in df.groupby("product").amount.sum().items(): res[f"Product | {k}"] = v
for k, v in df.groupby(df.order_date.dt.month).amount.sum().items(): res[f"Month | {k}"] = v
for k, v in df.groupby("category").amount.mean().items(): res[f"Avg order | {k}"] = v
elapsed = time.perf_counter() - start

pd.Series(res, name="python").to_csv("python_results.csv", index_label="metric")
print(f"Python finished {len(res)} calculations in {elapsed:.3f} seconds")

reg = df.groupby("region").amount.sum().sort_values()
fig, ax = plt.subplots(figsize=(7, 4)); (reg / 1e5).plot.barh(ax=ax, color="#059669")
ax.set_title("Sales by region (Rs lakh)"); ax.set_ylabel(""); ax.spines[["top", "right"]].set_visible(False)
plt.tight_layout(); plt.savefig("region-chart.png", dpi=120)
