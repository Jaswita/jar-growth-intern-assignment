# Jar Growth Intern Assignment: Question 1 (Sales Analysis)

Python analysis of an orders dataset (500 orders, 1,500 order lines, Apr 2018 to Mar 2019) covering sales and profitability by category, target achievement for Furniture, and regional performance. A short SQL script re-checks the main numbers.

## What is here

| File | What it does |
|---|---|
| `q1_analysis.py` | The full analysis with pandas and matplotlib. Prints the tables and saves the charts. |
| `q1_analysis.ipynb` | The same analysis as a notebook, with outputs and short takeaways. |
| `q1_sql_check.py` | Loads the cleaned data into SQLite, answers the key questions with SQL, and checks every result against pandas. |
| `charts/` | Charts produced by the analysis. |

## Key findings

- **Categories:** Electronics has the highest sales (₹1,65,267) and profit per order (₹51.44). Clothing has the best margin (8.03%). Furniture is weakest, with a 1.81% margin, because Tables (-17.7%) and Chairs (1.7%) lose or barely make money.
- **Timing:** from April to September 2018, 69% of order lines lost money. From October to March only 10.5% did.
- **Furniture targets:** they rise smoothly, about 1% a month. The big target jump is Electronics in Jan-19 (+77.8%).
- **Regions:** among the top 5 states by order count, Punjab loses money (-₹24 per order, mostly on Electronics). Mumbai has a 2.7% margin against 13.6% in Pune.

![Category metrics](charts/q1_p1_category_metrics.png)
![Actual vs target](charts/q1_p2_actual_vs_target.png)
![Top 5 states](charts/q1_p3_top5_states.png)

## Data issues I found and fixed

- Excel had swapped day and month on 193 of 500 order dates (1 April showed as 4 January). I repaired them and checked that dates now run in order of Order ID.
- The target months ("Apr-18") were read as 18 April of the current year. I fixed the month and year.
- Chandigarh appears under both Punjab and Haryana in the data. I kept it as given.

## Definitions

- **Profit margin** = total profit / total sales x 100.
- **Average profit per order** (by category) = total profit of the category / number of orders containing it. For a state, it is total profit / number of orders.

## How to run

The assignment data is not included in this repo. Put the three Excel files in the same folder as the scripts: `List of Orders.xlsx`, `Order Details.xlsx` and `Sales target.xlsx`. Then:

```
pip install -r requirements.txt
python q1_analysis.py
python q1_sql_check.py
```

The write-up for all three assignment questions (analysis, app exploration and product ideas) is in the PDF submitted with the assignment.
