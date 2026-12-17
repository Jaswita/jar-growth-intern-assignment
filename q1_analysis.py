"""
Jar Growth Intern Assignment - Question 1: Sales Analysis
Run:  python q1_analysis.py      (needs pandas, openpyxl, matplotlib)
Outputs: printed tables, outputs/*.csv, charts/*.png
"""
import datetime as dt
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

HERE = Path(__file__).parent
OUT, CH = HERE / "outputs", HERE / "charts"
OUT.mkdir(exist_ok=True)
CH.mkdir(exist_ok=True)
pd.set_option("display.width", 200, "display.max_columns", 30)
pd.options.display.float_format = "{:,.2f}".format


def hdr(t):
    print("\n" + "=" * 90 + f"\n{t}\n" + "=" * 90)


# ----------------------------------------------------------------------------
# 0. LOAD + CLEAN
# ----------------------------------------------------------------------------
orders = pd.read_excel(HERE / "List of Orders.xlsx")
details = pd.read_excel(HERE / "Order Details.xlsx")
targets = pd.read_excel(HERE / "Sales target.xlsx")


def fix_order_date(v):
    """Dates are DD-MM-YYYY. Excel turned the 193 values with day<=12 into real
    datetimes with day and month SWAPPED (01-04-2018 -> 2018-01-04). The other
    307 are untouched text. Undo the swap for datetimes, parse the text as DD-MM."""
    if isinstance(v, (dt.datetime, pd.Timestamp)):
        return pd.Timestamp(year=v.year, month=v.day, day=v.month)
    return pd.to_datetime(v, format="%d-%m-%Y")


orders["Order Date"] = orders["Order Date"].map(fix_order_date)

# Targets: "Apr-18" (Apr 2018) was read as 18-Apr-<current year>. Month is right,
# year is the "day" number.
targets["Month"] = targets["Month of Order Date"].map(
    lambda v: pd.Timestamp(year=2000 + v.day, month=v.month, day=1)
)
targets = targets.drop(columns="Month of Order Date")

hdr("0. DATA QUALITY CHECKS")
# date repair check: IDs are issued sequentially, so dates must never go backwards
o_sorted = orders.sort_values("Order ID")
assert o_sorted["Order Date"].is_monotonic_increasing, "date repair failed"
assert orders["Order Date"].min() == pd.Timestamp("2018-04-01")
assert orders["Order Date"].max() == pd.Timestamp("2019-03-31")
assert orders["Order ID"].is_unique
assert set(details["Order ID"]) == set(orders["Order ID"])
assert orders.isna().sum().sum() == details.isna().sum().sum() == 0
assert targets["Month"].min() == pd.Timestamp("2018-04-01")
assert targets["Month"].max() == pd.Timestamp("2019-03-01")
print(f"orders={len(orders)}  detail lines={len(details)}  target rows={len(targets)}")
print(f"order dates: {orders['Order Date'].min():%d-%b-%Y} -> {orders['Order Date'].max():%d-%b-%Y} "
      "(day/month swap repaired; IDs and dates now rise together)")
print("lines per order:", details.groupby("Order ID").size().describe()[["min", "mean", "max"]].to_dict())
print("loss-making line items:", f"{(details.Profit < 0).mean():.1%}")
print("City/State oddities kept as given (flagged, not altered):")
print(orders.groupby("City").State.nunique().loc[lambda s: s > 1].index.tolist(),
      "-> Chandigarh appears under Punjab AND Haryana; 'Delhi' city appears under Madhya Pradesh")

# ----------------------------------------------------------------------------
# PART 1  Sales & profitability by category
# ----------------------------------------------------------------------------
hdr("Q1 PART 1: SALES & PROFITABILITY BY CATEGORY")
m = orders.merge(details, on="Order ID", how="inner", validate="one_to_many")
assert len(m) == len(details) == 1500
assert m.Amount.sum() == details.Amount.sum()
m["Month"] = m["Order Date"].dt.to_period("M").dt.to_timestamp()

# profit of each category inside each order, then average over the orders that contain it
oc = m.groupby(["Order ID", "Category"], as_index=False)[["Amount", "Profit"]].sum()

cat = m.groupby("Category").agg(
    Total_Sales=("Amount", "sum"),
    Total_Profit=("Profit", "sum"),
    Line_Items=("Amount", "size"),
    Units=("Quantity", "sum"),
    Loss_Line_Pct=("Profit", lambda s: (s < 0).mean() * 100),
)
cat["Orders_With_Category"] = oc.groupby("Category")["Order ID"].nunique()
cat["Avg_Profit_per_Order"] = cat.Total_Profit / cat.Orders_With_Category      # per (order, category)
cat["Avg_Profit_per_Line"] = cat.Total_Profit / cat.Line_Items
cat["Profit_Margin_%"] = cat.Total_Profit / cat.Total_Sales * 100               # ratio of sums
cat["Sales_Share_%"] = cat.Total_Sales / cat.Total_Sales.sum() * 100
cat["Profit_Share_%"] = cat.Total_Profit / cat.Total_Profit.sum() * 100
cat["Avg_Selling_Price_per_Unit"] = cat.Total_Sales / cat.Units
cat = cat.sort_values("Total_Sales", ascending=False)
print(cat.round(2).T)
overall_margin = cat.Total_Profit.sum() / cat.Total_Sales.sum() * 100
print(f"\nTOTAL: sales={cat.Total_Sales.sum():,}  profit={cat.Total_Profit.sum():,}  margin={overall_margin:.2f}%")
cat.round(2).to_csv(OUT / "q1_p1_category_summary.csv")

print("\nRanking (1 = best):")
rank = pd.DataFrame({
    "Sales": cat.Total_Sales.rank(ascending=False),
    "Avg profit/order": cat.Avg_Profit_per_Order.rank(ascending=False),
    "Margin %": cat["Profit_Margin_%"].rank(ascending=False),
}).astype(int)
print(rank)

# Sub-category drill-down (explains WHY)
sub = m.groupby(["Category", "Sub-Category"]).agg(
    Sales=("Amount", "sum"), Profit=("Profit", "sum"), Lines=("Amount", "size"),
    Units=("Quantity", "sum"), Loss_Line_Pct=("Profit", lambda s: (s < 0).mean() * 100),
    Loss_Amount=("Profit", lambda s: s[s < 0].sum()),
)
sub["Margin_%"] = sub.Profit / sub.Sales * 100
sub["Price_per_Unit"] = sub.Sales / sub.Units
sub = sub.sort_values(["Category", "Margin_%"], ascending=[True, False])
hdr("Sub-category drill-down")
print(sub.round(2))
sub.round(2).to_csv(OUT / "q1_p1_subcategory_summary.csv")

# Loss concentration: how much profit do loss-making lines destroy, per category
loss = m.assign(Loss=m.Profit.clip(upper=0), Gain=m.Profit.clip(lower=0)).groupby("Category")[["Gain", "Loss"]].sum()
loss["Loss_as_%_of_Gain"] = -loss.Loss / loss.Gain * 100
print("\nGross profit on winning lines vs losses on losing lines:")
print(loss.round(1))

# Order-level economics
ord_lvl = m.groupby("Order ID").agg(Sales=("Amount", "sum"), Profit=("Profit", "sum"))
print(f"\nOrder level: avg order value={ord_lvl.Sales.mean():,.0f}, avg profit/order={ord_lvl.Profit.mean():,.1f}, "
      f"loss-making orders={(ord_lvl.Profit < 0).mean():.1%}")

# ----------------------------------------------------------------------------
# PART 2  Furniture target MoM + actual vs target
# ----------------------------------------------------------------------------
hdr("Q1 PART 2: TARGET ACHIEVEMENT")
tp = targets.pivot(index="Month", columns="Category", values="Target").sort_index()
tp_pct = tp.pct_change() * 100

fur = pd.DataFrame({"Target": tp.Furniture, "MoM_Change_Abs": tp.Furniture.diff(), "MoM_Change_%": tp_pct.Furniture})
print("Furniture target, month over month:")
print(fur.assign(Month=fur.index.strftime("%b-%y")).set_index("Month").round(2))
ch = fur["MoM_Change_%"].dropna()
mu, sd = ch.mean(), ch.std()
print(f"\nMoM change: mean={mu:.2f}%  std={sd:.2f}pp  min={ch.min():.2f}%  max={ch.max():.2f}%")
flag = ch[(ch - mu).abs() > sd]
print("Months deviating by >1 std from mean change:", {k.strftime('%b-%y'): round(v, 2) for k, v in flag.items()})
print(f"Cumulative: {tp.Furniture.iloc[0]:,} -> {tp.Furniture.iloc[-1]:,} = +{(tp.Furniture.iloc[-1] / tp.Furniture.iloc[0] - 1) * 100:.1f}% over 11 months")
fur.round(2).to_csv(OUT / "q1_p2_furniture_target_mom.csv")

print("\nContext: MoM % change in target, all categories (to find the real fluctuations):")
big = tp_pct.stack().loc[lambda s: s.abs() > 5]
print({f"{k[0]:%b-%y} {k[1]}": round(v, 1) for k, v in big.items()})
tp_pct.round(2).assign(M=lambda d: d.index.strftime("%b-%y")).set_index("M").to_csv(OUT / "q1_p2_all_targets_mom.csv")

# Actual vs target (extra: brief gives targets only, actuals come from the orders)
act = m.groupby(["Month", "Category"])["Amount"].sum().unstack()
act_p = m.groupby(["Month", "Category"])["Profit"].sum().unstack()
avt = pd.concat({"Actual": act, "Target": tp}, axis=1)
ach = (act / tp * 100)
hdr("Actual monthly sales vs target (achievement %)")
print(ach.assign(M=ach.index.strftime("%b-%y")).set_index("M").round(0))
summary = pd.DataFrame({"Actual_Sales": act.sum(), "Target": tp.sum()})
summary["Achievement_%"] = summary.Actual_Sales / summary.Target * 100
summary["Months_Target_Met"] = (act >= tp).sum()
summary["Avg_Monthly_Actual"] = act.mean()
summary["Avg_Monthly_Target"] = tp.mean()
summary["Actual_CV_%"] = act.std() / act.mean() * 100
summary["Target_CV_%"] = tp.std() / tp.mean() * 100
print(summary.round(1))
fa = act.Furniture.pct_change() * 100
print("\nFurniture actual MoM % vs target MoM %:")
print(pd.DataFrame({"Actual": act.Furniture, "Target": tp.Furniture, "Actual_MoM_%": fa, "Target_MoM_%": tp_pct.Furniture,
                    "Ach_%": ach.Furniture}).assign(M=lambda d: d.index.strftime("%b-%y")).set_index("M").round(1))
corr = act.Furniture.corr(tp.Furniture)
print(f"Correlation Furniture actual vs target: {corr:.2f}")
ach.round(1).to_csv(OUT / "q1_p2_achievement_pct.csv")
summary.round(1).to_csv(OUT / "q1_p2_target_summary.csv")
monthly_all = m.groupby("Month")[["Amount", "Profit"]].sum()
monthly_all["Margin_%"] = monthly_all.Profit / monthly_all.Amount * 100
print("\nTotal monthly sales/profit:")
print(monthly_all.assign(M=monthly_all.index.strftime("%b-%y")).set_index("M").round(1))

# ----------------------------------------------------------------------------
# PART 3  Regions
# ----------------------------------------------------------------------------
hdr("Q1 PART 3: REGIONAL PERFORMANCE")
state_orders = orders.groupby("State")["Order ID"].nunique().rename("Orders").sort_values(ascending=False)
print("Order count by state (all):")
print(state_orders.to_string())
cut = state_orders.iloc[4]
print(f"\n5th place has {cut} orders; next is {state_orders.iloc[5]} -> no tie at the cut-off:", state_orders.iloc[5] != cut)

def region_table(keys):
    g = m.groupby(keys).agg(Orders=("Order ID", "nunique"), Sales=("Amount", "sum"), Profit=("Profit", "sum"),
                            Lines=("Amount", "size"))
    g["Avg_Profit_per_Order"] = g.Profit / g.Orders
    g["Avg_Profit_per_Line"] = g.Profit / g.Lines
    g["Margin_%"] = g.Profit / g.Sales * 100
    g["Avg_Order_Value"] = g.Sales / g.Orders
    g["Sales_Share_%"] = g.Sales / m.Amount.sum() * 100
    return g

st = region_table("State").sort_values("Orders", ascending=False)
top5 = st.head(5)
print("\nTOP 5 STATES BY ORDER COUNT:")
print(top5.round(2))
print("\nALL STATES (sorted by orders):")
print(st.round(2))
st.round(2).to_csv(OUT / "q1_p3_all_states.csv")
top5.round(2).to_csv(OUT / "q1_p3_top5_states.csv")

ct = region_table(["State", "City"]).sort_values("Sales", ascending=False)
print("\nCITY LEVEL:")
print(ct.round(2))
ct.round(2).to_csv(OUT / "q1_p3_cities.csv")

print("\nTop-5 states: margin by category")
t5 = m[m.State.isin(top5.index)]
sc = t5.groupby(["State", "Category"]).agg(Sales=("Amount", "sum"), Profit=("Profit", "sum"))
sc["Margin_%"] = sc.Profit / sc.Sales * 100
print(sc.round(1).unstack("Category"))
all_sc = m.groupby(["State", "Category"]).agg(Sales=("Amount", "sum"), Profit=("Profit", "sum"))
all_sc["Margin_%"] = all_sc.Profit / all_sc.Sales * 100
all_sc.round(1).to_csv(OUT / "q1_p3_state_category.csv")

print(f"\nTop 5 share of orders: {top5.Orders.sum() / len(orders):.1%}  sales: {top5.Sales.sum() / m.Amount.sum():.1%}  "
      f"profit: {top5.Profit.sum() / m.Profit.sum():.1%}")
print("States with negative total profit:", st[st.Profit < 0].index.tolist())
print("Spread: best margin", st["Margin_%"].idxmax(), f"{st['Margin_%'].max():.1f}%", "| worst", st["Margin_%"].idxmin(), f"{st['Margin_%'].min():.1f}%")

# Is the top-5 ranking robust to how "profit" is averaged? and to small samples?
print("\nStates with fewer than 10 orders (treat their ratios cautiously):", st[st.Orders < 10].index.tolist())

# ----------------------------------------------------------------------------
# CHARTS
# ----------------------------------------------------------------------------
COL = {"Clothing": "#2a9d8f", "Electronics": "#e9c46a", "Furniture": "#e76f51"}
plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False})

# 1 category sales / margin / avg profit
fig, ax = plt.subplots(1, 3, figsize=(14, 4.2))
for a, col, ttl, fmt in [(ax[0], "Total_Sales", "Total sales (INR)", "{:,.0f}"),
                         (ax[1], "Avg_Profit_per_Order", "Avg profit per order (INR)", "{:,.1f}"),
                         (ax[2], "Profit_Margin_%", "Profit margin (%)", "{:.1f}%")]:
    b = a.bar(cat.index, cat[col], color=[COL[c] for c in cat.index])
    a.set_title(ttl, loc="left", fontweight="bold")
    a.bar_label(b, labels=[fmt.format(v) for v in cat[col]], padding=2)
    a.set_ylim(0, cat[col].max() * 1.15)
fig.tight_layout(); fig.savefig(CH / "q1_p1_category_metrics.png", dpi=150); plt.close(fig)

# 2 sub-category margins
s2 = sub.reset_index().sort_values("Margin_%")
fig, a = plt.subplots(figsize=(8, 6))
b = a.barh(s2["Sub-Category"], s2["Margin_%"], color=[COL[c] for c in s2.Category])
a.axvline(0, color="k", lw=.8)
a.bar_label(b, labels=[f"{v:.1f}%" for v in s2["Margin_%"]], padding=3)
a.set_title("Profit margin by sub-category", loc="left", fontweight="bold")
a.legend(handles=[plt.Rectangle((0, 0), 1, 1, color=c) for c in COL.values()], labels=COL.keys(), loc="lower right")
fig.tight_layout(); fig.savefig(CH / "q1_p1_subcategory_margin.png", dpi=150); plt.close(fig)

# 3 Furniture target + MoM
fig, ax = plt.subplots(1, 2, figsize=(13, 4.2))
x = tp.index.strftime("%b-%y")
ax[0].plot(x, tp.Furniture, marker="o", color=COL["Furniture"], label="Target")
ax[0].plot(x, act.Furniture, marker="s", color="#264653", label="Actual sales")
ax[0].set_title("Furniture: target vs actual sales", loc="left", fontweight="bold"); ax[0].legend()
ax[0].tick_params(axis="x", rotation=45)
vals = fur["MoM_Change_%"].dropna()
b = ax[1].bar(vals.index.strftime("%b-%y"), vals, color=COL["Furniture"])
ax[1].bar_label(b, labels=[f"{v:.1f}%" for v in vals], padding=2, fontsize=8)
ax[1].axhline(mu, color="k", ls="--", lw=.8); ax[1].text(0, mu + .05, f"mean {mu:.2f}%", fontsize=8)
ax[1].set_title("Furniture target: month-over-month change", loc="left", fontweight="bold")
ax[1].tick_params(axis="x", rotation=45)
fig.tight_layout(); fig.savefig(CH / "q1_p2_furniture_target.png", dpi=150); plt.close(fig)

# 4 achievement all categories
fig, ax = plt.subplots(1, 3, figsize=(14, 4), sharey=False)
for a, c in zip(ax, ["Furniture", "Clothing", "Electronics"]):
    a.step(x, tp[c], where="mid", color="k", label="Target")
    a.plot(x, act[c], marker="o", color=COL[c], label="Actual")
    a.set_title(c, loc="left", fontweight="bold"); a.tick_params(axis="x", rotation=60, labelsize=8)
ax[0].legend()
fig.suptitle("Monthly actual sales vs target", x=.01, ha="left", fontweight="bold")
fig.tight_layout(); fig.savefig(CH / "q1_p2_actual_vs_target.png", dpi=150); plt.close(fig)

# 5 top-5 states: sales | avg profit per order (negative values shown)
fig, ax = plt.subplots(1, 2, figsize=(13, 4.5))
b = ax[0].bar(top5.index, top5.Sales, color="#457b9d")
ax[0].bar_label(b, labels=[f"{v:,.0f}\n{o} orders" for v, o in zip(top5.Sales, top5.Orders)], padding=2, fontsize=8)
ax[0].set_ylim(0, top5.Sales.max() * 1.2); ax[0].set_title("Total sales (INR)", loc="left", fontweight="bold")
v = top5["Avg_Profit_per_Order"]
b = ax[1].bar(top5.index, v, color=["#e63946" if x < 0 else "#2a9d8f" for x in v])
ax[1].axhline(0, color="k", lw=.8)
ax[1].bar_label(b, labels=[f"{x:.0f}\n(margin {mg:.1f}%)" for x, mg in zip(v, top5["Margin_%"])], padding=2, fontsize=8)
ax[1].set_ylim(min(v.min() * 1.6, -10), v.max() * 1.3)
ax[1].set_title("Average profit per order (INR)", loc="left", fontweight="bold")
for a_ in ax: a_.tick_params(axis="x", rotation=15)
fig.suptitle("Top 5 states by order count", x=.01, ha="left", fontweight="bold")
fig.tight_layout(); fig.savefig(CH / "q1_p3_top5_states.png", dpi=150); plt.close(fig)

# 6 state margin all states
s6 = st.sort_values("Margin_%")
fig, a = plt.subplots(figsize=(8, 6))
b = a.barh(s6.index, s6["Margin_%"], color=["#e63946" if v < 0 else "#2a9d8f" for v in s6["Margin_%"]])
a.axvline(0, color="k", lw=.8)
a.bar_label(b, labels=[f"{v:.1f}% (n={n})" for v, n in zip(s6["Margin_%"], s6.Orders)], padding=3, fontsize=8)
a.set_title("Profit margin by state (n = orders)", loc="left", fontweight="bold")
fig.tight_layout(); fig.savefig(CH / "q1_p3_state_margin.png", dpi=150); plt.close(fig)

# 7 state x category heatmap
hm = all_sc["Margin_%"].unstack().loc[st.index]
fig, a = plt.subplots(figsize=(6, 7))
im = a.imshow(hm.values, cmap="RdYlGn", vmin=-30, vmax=30, aspect="auto")
a.set_xticks(range(3)); a.set_xticklabels(hm.columns); a.set_yticks(range(len(hm))); a.set_yticklabels(hm.index)
for i in range(hm.shape[0]):
    for j in range(hm.shape[1]):
        a.text(j, i, f"{hm.iloc[i, j]:.0f}", ha="center", va="center", fontsize=8)
a.set_title("Margin % by state x category\n(states ordered by order count)", loc="left", fontweight="bold")
fig.tight_layout(); fig.savefig(CH / "q1_p3_state_category_heatmap.png", dpi=150); plt.close(fig)

print("\nDone. Tables -> outputs/, charts -> charts/")
