"""
SQL cross-check for Question 1.
Loads the same cleaned data into an in-memory SQLite database, answers the key
questions with plain SQL, and checks every result against pandas.
Run:  python q1_sql_check.py     (needs pandas + openpyxl; sqlite3 comes with Python)
"""
import datetime as dt
import sqlite3
from pathlib import Path

import pandas as pd

HERE = Path(__file__).parent
orders = pd.read_excel(HERE / "List of Orders.xlsx")
details = pd.read_excel(HERE / "Order Details.xlsx")
targets = pd.read_excel(HERE / "Sales target.xlsx")


# same date repair as in the Python analysis (Excel swapped day and month on 193 dates)
def fix_date(v):
    if isinstance(v, (dt.datetime, pd.Timestamp)):
        return pd.Timestamp(year=v.year, month=v.day, day=v.month)
    return pd.to_datetime(v, format="%d-%m-%Y")


orders["OrderDate"] = orders["Order Date"].map(fix_date).dt.strftime("%Y-%m-%d")
targets["Month"] = targets["Month of Order Date"].map(
    lambda v: pd.Timestamp(year=2000 + v.day, month=v.month, day=1).strftime("%Y-%m"))

con = sqlite3.connect(":memory:")
orders.rename(columns={"Order ID": "OrderID"})[["OrderID", "OrderDate", "State", "City"]].to_sql("orders", con, index=False)
details.rename(columns={"Order ID": "OrderID", "Sub-Category": "SubCategory"}).to_sql("details", con, index=False)
targets[["Month", "Category", "Target"]].to_sql("targets", con, index=False)

# merged view = the "merge on Order ID" step
con.execute("""CREATE VIEW merged AS
               SELECT o.OrderID, o.OrderDate, o.State, o.City, d.Category, d.SubCategory, d.Amount, d.Profit
               FROM orders o JOIN details d ON d.OrderID = o.OrderID""")

QUERIES = {
"1. Sales, profit, margin and avg profit per order by category": """
SELECT Category,
       SUM(Amount)                                           AS total_sales,
       SUM(Profit)                                           AS total_profit,
       ROUND(SUM(Profit) * 100.0 / SUM(Amount), 2)           AS margin_pct,
       ROUND(SUM(Profit) * 1.0 / COUNT(DISTINCT OrderID), 2) AS avg_profit_per_order
FROM merged
GROUP BY Category
ORDER BY total_sales DESC;""",

"2. Top 5 states by order count": """
SELECT State,
       COUNT(DISTINCT OrderID)                               AS orders,
       SUM(Amount)                                           AS total_sales,
       ROUND(SUM(Profit) * 1.0 / COUNT(DISTINCT OrderID), 2) AS avg_profit_per_order
FROM merged
GROUP BY State
ORDER BY orders DESC
LIMIT 5;""",

"3. Furniture target, month over month": """
SELECT Month, Target,
       ROUND((Target - LAG(Target) OVER (ORDER BY Month)) * 100.0
             / LAG(Target) OVER (ORDER BY Month), 2)         AS mom_change_pct
FROM targets
WHERE Category = 'Furniture'
ORDER BY Month;""",

"4. Loss-making order lines, Apr-Sep vs Oct-Mar": """
SELECT CASE WHEN substr(OrderDate, 6, 2) BETWEEN '04' AND '09'
            THEN 'Apr-Sep 2018' ELSE 'Oct 2018-Mar 2019' END AS period,
       COUNT(*)                                               AS order_lines,
       ROUND(100.0 * SUM(Profit < 0) / COUNT(*), 1)           AS loss_making_pct
FROM merged
GROUP BY period
ORDER BY period;""",
}

res = {k: pd.read_sql_query(q, con) for k, q in QUERIES.items()}
for k, df in res.items():
    print("\n" + k + "\n" + df.to_string(index=False))

# ---- compare with pandas (independent calculation) ----
m = orders.rename(columns={"Order ID": "OrderID"}).merge(details.rename(columns={"Order ID": "OrderID"}), on="OrderID")
assert len(m) == 1500

r1 = res["1. Sales, profit, margin and avg profit per order by category"].set_index("Category")
g = m.groupby("Category").agg(s=("Amount", "sum"), p=("Profit", "sum"), n=("OrderID", "nunique"))
for c in g.index:
    assert r1.loc[c, "total_sales"] == g.loc[c, "s"] and r1.loc[c, "total_profit"] == g.loc[c, "p"]
    assert abs(r1.loc[c, "margin_pct"] - g.loc[c, "p"] / g.loc[c, "s"] * 100) < 0.006
    assert abs(r1.loc[c, "avg_profit_per_order"] - g.loc[c, "p"] / g.loc[c, "n"]) < 0.006

r2 = res["2. Top 5 states by order count"].set_index("State")
s = m.groupby("State").agg(o=("OrderID", "nunique"), s=("Amount", "sum"), p=("Profit", "sum")).sort_values("o", ascending=False).head(5)
assert list(r2.index) == list(s.index)
for st in s.index:
    assert r2.loc[st, "orders"] == s.loc[st, "o"] and r2.loc[st, "total_sales"] == s.loc[st, "s"]
    assert abs(r2.loc[st, "avg_profit_per_order"] - s.loc[st, "p"] / s.loc[st, "o"]) < 0.006

r3 = res["3. Furniture target, month over month"]
f = targets[targets.Category == "Furniture"].sort_values("Month")["Target"].pct_change() * 100
assert ((r3["mom_change_pct"].iloc[1:].values - f.iloc[1:].values).__abs__() < 0.006).all()

r4 = res["4. Loss-making order lines, Apr-Sep vs Oct-Mar"].set_index("period")
mm = pd.to_datetime(m["OrderDate"]).dt.month
h1 = (m.Profit[(mm >= 4) & (mm <= 9)] < 0).mean() * 100
h2 = (m.Profit[~((mm >= 4) & (mm <= 9))] < 0).mean() * 100
assert abs(r4.loc["Apr-Sep 2018", "loss_making_pct"] - h1) < 0.06 and abs(r4.loc["Oct 2018-Mar 2019", "loss_making_pct"] - h2) < 0.06

print("\nAll SQL results match the pandas results.")
