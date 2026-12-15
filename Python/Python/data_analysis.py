
import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path

Path("Reports").mkdir(exist_ok=True)
Path("Dashboard").mkdir(exist_ok=True)

df = pd.read_excel(
    "Dataset/Cleaned_Business_Sales_Data.xlsx",
    sheet_name="Cleaned_Data"
)

print("========== EXPLORATORY DATA ANALYSIS ==========")

# 1. Overall business KPIs
total_sales = df["Sales_Amount"].sum()
total_orders = df["Order_ID"].nunique()
total_quantity = df["Quantity"].sum()
average_order_value = total_sales / total_orders
average_discount = df["Discount"].mean()

print("\n1. BUSINESS KPIs")
print("Total Sales:", round(total_sales, 2))
print("Total Orders:", total_orders)
print("Total Quantity Sold:", total_quantity)
print("Average Order Value:", round(average_order_value, 2))
print("Average Discount:", round(average_discount, 2))

# 2. Sales by region
print("\n2. SALES BY REGION")
region_sales = df.groupby("Region")["Sales_Amount"].sum().sort_values(ascending=False)
print(region_sales)

# 3. Sales by product category
print("\n3. SALES BY CATEGORY")
category_sales = df.groupby("Product_Category")["Sales_Amount"].sum().sort_values(ascending=False)
print(category_sales)

# 4. Top 10 products
print("\n4. TOP 10 PRODUCTS")
top_products = df.groupby("Product_Name")["Sales_Amount"].sum().sort_values(ascending=False).head(10)
print(top_products)

# 5. Payment mode analysis
print("\n5. PAYMENT MODE")
payment_analysis = df.groupby("Payment_Mode")["Order_ID"].nunique().sort_values(ascending=False)
print(payment_analysis)

# 6. Monthly sales trend
df["Month"] = df["Order_Date"].dt.to_period("M").astype(str)
monthly_sales = df.groupby("Month")["Sales_Amount"].sum()

print("\n6. MONTHLY SALES TREND")
print(monthly_sales)

# Export analysis results
with pd.ExcelWriter("Reports/Business_Analysis_Report.xlsx") as writer:
    region_sales.to_excel(writer, sheet_name="Sales_by_Region")
    category_sales.to_excel(writer, sheet_name="Sales_by_Category")
    top_products.to_excel(writer, sheet_name="Top_10_Products")
    payment_analysis.to_excel(writer, sheet_name="Payment_Mode")
    monthly_sales.to_excel(writer, sheet_name="Monthly_Sales")

# 7. Generate charts
plt.figure(figsize=(9, 5))
region_sales.plot(kind="bar", title="Sales by Region")
plt.ylabel("Sales Amount")
plt.tight_layout()
plt.savefig("Dashboard/Sales_by_Region.png")
plt.close()

plt.figure(figsize=(9, 5))
category_sales.plot(kind="bar", title="Sales by Product Category")
plt.ylabel("Sales Amount")
plt.tight_layout()
plt.savefig("Dashboard/Sales_by_Category.png")
plt.close()

plt.figure(figsize=(10, 5))
top_products.plot(kind="bar", title="Top 10 Products by Sales")
plt.ylabel("Sales Amount")
plt.tight_layout()
plt.savefig("Dashboard/Top_10_Products.png")
plt.close()

plt.figure(figsize=(10, 5))
monthly_sales.plot(kind="line", marker="o", title="Monthly Sales Trend")
plt.ylabel("Sales Amount")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("Dashboard/Monthly_Sales_Trend.png")
plt.close()

print("\nAnalysis report saved in Reports folder.")
print("Charts saved in Dashboard folder.")
print("\nEDA COMPLETED SUCCESSFULLY!")
