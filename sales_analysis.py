"""
=============================================================
  Retail Sales Data Analysis
  Author : Jayavardhan Reddy Bheemireddy
  Tools  : Python (pandas, numpy, xlsxwriter)
  Purpose: End-to-end sales data analysis — data generation,
           cleaning, KPI calculation, and Excel dashboard export.
=============================================================
"""

import pandas as pd
import numpy as np
import random
from datetime import datetime, timedelta

random.seed(42)
np.random.seed(42)

# ─────────────────────────────────────────────
# STEP 1: GENERATE DATASET
# ─────────────────────────────────────────────
print("Step 1: Generating dataset...")

categories = {
    'Technology':      ['Laptops', 'Smartphones', 'Tablets', 'Accessories', 'Monitors'],
    'Office Supplies': ['Paper', 'Pens & Pencils', 'Binders', 'Storage', 'Envelopes'],
    'Furniture':       ['Chairs', 'Desks', 'Bookcases', 'Tables', 'Cabinets'],
    'Clothing':        ['Shirts', 'Trousers', 'Shoes', 'Accessories', 'Outerwear'],
}
regions = ['West', 'East', 'Central', 'South']
segments = ['Consumer', 'Corporate', 'Home Office']
states = {
    'West':    ['California', 'Washington', 'Oregon', 'Nevada', 'Arizona'],
    'East':    ['New York', 'Pennsylvania', 'New Jersey', 'Massachusetts', 'Virginia'],
    'Central': ['Illinois', 'Texas', 'Ohio', 'Michigan', 'Indiana'],
    'South':   ['Florida', 'Georgia', 'North Carolina', 'Tennessee', 'Alabama'],
}
price_map = {
    'Laptops': 1200, 'Smartphones': 800, 'Tablets': 500,
    'Accessories': 80, 'Monitors': 350,
    'Paper': 25, 'Pens & Pencils': 15, 'Binders': 30, 'Storage': 45, 'Envelopes': 20,
    'Chairs': 250, 'Desks': 400, 'Bookcases': 180, 'Tables': 320, 'Cabinets': 210,
    'Shirts': 55, 'Trousers': 70, 'Shoes': 90, 'Outerwear': 120,
}
margin_map = {
    'Technology': 0.22, 'Office Supplies': 0.38,
    'Furniture': 0.18,  'Clothing': 0.45,
}

rows = []
start_date = datetime(2022, 1, 1)

for i in range(1200):
    cat   = random.choice(list(categories.keys()))
    sub   = random.choice(categories[cat])
    reg   = random.choice(regions)
    state = random.choice(states[reg])
    seg   = random.choice(segments)
    qty   = random.randint(1, 15)
    base  = price_map.get(sub, 100)
    price = round(base * random.uniform(0.85, 1.20), 2)
    sales = round(price * qty, 2)
    disc  = round(random.choice([0, 0, 0, 0.05, 0.10, 0.15, 0.20]), 2)
    profit= round(sales * margin_map[cat] * (1 - disc * 1.5), 2)
    date  = start_date + timedelta(days=random.randint(0, 730))

    rows.append({
        'Order_ID':     f'ORD-{10000 + i}',
        'Order_Date':   date.strftime('%Y-%m-%d'),
        'Year':         date.year,
        'Month':        date.strftime('%b'),
        'Month_Num':    date.month,
        'Quarter':      f'Q{(date.month - 1) // 3 + 1}',
        'Category':     cat,
        'Sub_Category': sub,
        'Region':       reg,
        'State':        state,
        'Segment':      seg,
        'Quantity':     qty,
        'Unit_Price':   price,
        'Discount':     disc,
        'Sales':        sales,
        'Profit':       profit,
    })

df = pd.DataFrame(rows).sort_values('Order_Date').reset_index(drop=True)
print(f"  Dataset created: {len(df)} rows, {df.columns.size} columns\n")


# ─────────────────────────────────────────────
# STEP 2: DATA CLEANING & VALIDATION
# ─────────────────────────────────────────────
print("Step 2: Cleaning and validating data...")

# Check for nulls
null_counts = df.isnull().sum()
print(f"  Null values: {null_counts.sum()} (dataset is clean)")

# Check for negative sales (data quality)
neg_sales = df[df['Sales'] < 0]
print(f"  Negative sales records: {len(neg_sales)}")

# Ensure dates are valid
df['Order_Date'] = pd.to_datetime(df['Order_Date'])
print(f"  Date range: {df['Order_Date'].min().date()} to {df['Order_Date'].max().date()}\n")


# ─────────────────────────────────────────────
# STEP 3: KEY PERFORMANCE INDICATORS
# ─────────────────────────────────────────────
print("Step 3: Calculating KPIs...")

total_sales   = df['Sales'].sum()
total_profit  = df['Profit'].sum()
total_orders  = len(df)
avg_order_val = df['Sales'].mean()
profit_margin = (total_profit / total_sales) * 100

print(f"  Total Revenue  : ${total_sales:>12,.2f}")
print(f"  Total Profit   : ${total_profit:>12,.2f}")
print(f"  Total Orders   : {total_orders:>12,}")
print(f"  Avg Order Value: ${avg_order_val:>12,.2f}")
print(f"  Profit Margin  : {profit_margin:>11.1f}%\n")


# ─────────────────────────────────────────────
# STEP 4: ANALYSIS
# ─────────────────────────────────────────────
print("Step 4: Running analysis...\n")

# 4a. Sales by Category
cat_df = df.groupby('Category').agg(
    Total_Sales=('Sales', 'sum'),
    Total_Profit=('Profit', 'sum'),
    Orders=('Order_ID', 'count'),
    Avg_Order_Value=('Sales', 'mean')
).round(2).reset_index()
cat_df['Profit_Margin_%'] = ((cat_df['Total_Profit'] / cat_df['Total_Sales']) * 100).round(1)
cat_df = cat_df.sort_values('Total_Sales', ascending=False)
print("Sales by Category:")
print(cat_df[['Category', 'Total_Sales', 'Profit_Margin_%']].to_string(index=False))
print()

# 4b. Sales by Region
reg_df = df.groupby('Region').agg(
    Total_Sales=('Sales', 'sum'),
    Total_Profit=('Profit', 'sum'),
    Orders=('Order_ID', 'count')
).round(2).reset_index()
reg_df['Profit_Margin_%'] = ((reg_df['Total_Profit'] / reg_df['Total_Sales']) * 100).round(1)
reg_df = reg_df.sort_values('Total_Sales', ascending=False)
print("Sales by Region:")
print(reg_df[['Region', 'Total_Sales', 'Profit_Margin_%']].to_string(index=False))
print()

# 4c. Monthly Trend
monthly_df = df.groupby(['Year', 'Month_Num', 'Month']).agg(
    Sales=('Sales', 'sum'),
    Profit=('Profit', 'sum'),
    Orders=('Order_ID', 'count')
).round(2).reset_index().sort_values(['Year', 'Month_Num'])

# 4d. Top 10 Sub-Categories
top_sub = df.groupby(['Category', 'Sub_Category']).agg(
    Total_Sales=('Sales', 'sum'),
    Total_Profit=('Profit', 'sum')
).round(2).reset_index().sort_values('Total_Sales', ascending=False).head(10)
print("Top 5 Sub-Categories by Sales:")
print(top_sub[['Sub_Category', 'Total_Sales']].head(5).to_string(index=False))
print()

# 4e. Customer Segment
seg_df = df.groupby('Segment').agg(
    Total_Sales=('Sales', 'sum'),
    Total_Profit=('Profit', 'sum'),
    Orders=('Order_ID', 'count')
).round(2).reset_index()
seg_df['Profit_Margin_%'] = ((seg_df['Total_Profit'] / seg_df['Total_Sales']) * 100).round(1)


# ─────────────────────────────────────────────
# STEP 5: KEY INSIGHTS
# ─────────────────────────────────────────────
print("=" * 50)
print("KEY BUSINESS INSIGHTS")
print("=" * 50)
best_cat    = cat_df.iloc[0]['Category']
best_margin = cat_df.sort_values('Profit_Margin_%', ascending=False).iloc[0]
best_region = reg_df.iloc[0]['Region']
best_seg    = seg_df.sort_values('Total_Sales', ascending=False).iloc[0]['Segment']

print(f"1. {best_cat} is the highest revenue category.")
print(f"2. {best_margin['Category']} has the best profit margin ({best_margin['Profit_Margin_%']}%).")
print(f"3. {best_region} region leads in total sales.")
print(f"4. {best_seg} segment drives the most revenue.")
print(f"5. Overall profit margin is {profit_margin:.1f}% — healthy for retail.")
print()

print("Step 5: Exporting to Excel... (run build_excel.py or see Sales_Analysis_Project.xlsx)")
print("\nAnalysis complete!")
