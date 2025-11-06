import os, pandas as pd, matplotlib.pyplot as plt
from openpyxl import Workbook

df = pd.read_csv("data/orders.csv", parse_dates=["order_date", "ship_date"])
df["revenue"] = df["quantity"] * df["unit_price"]
df["profit"] = df["revenue"] - df["shipping_cost"]

summary = (
  df.groupby("region")[["revenue", "profit", "quantity"]]
  .sum()
  .reset_index()
  .sort_values("revenue", ascending=False)
)

plt.figure(figsize=(8,5))
plt.bar(summary["region"], summary["revenue"])
plt.title("Total Revenue by Region")
plt.xlabel("Region")
plt.ylabel("Revenue ($)")
plt.tight_layout()
plt.savefig("dashboard/revenue_by_region.png")
plt.close()
print("✅ Chart exported")

wb = Workbook()
ws = wb.active
ws.title = "Summary"
ws.append(list(summary.columns))
for r in summary.itertuples(index=False):
  ws.append(list(r))
wb.save("dashboard/order_summary.xlsx")
print("✅ Excel report generated")
