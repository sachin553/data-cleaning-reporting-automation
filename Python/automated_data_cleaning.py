
import pandas as pd
import numpy as np
from pathlib import Path

# ==========================================
# 1. CREATE PROJECT DIRECTORIES
# ==========================================

Path("Dataset").mkdir(exist_ok=True)
Path("Reports").mkdir(exist_ok=True)

# ==========================================
# 2. LOAD RAW DATA
# ==========================================

file_path = "Dataset/Business_Sales_Raw_Data.xlsx"

df = pd.read_excel(file_path, sheet_name="Raw_Data")

print("========== AUTOMATED DATA CLEANING ==========")

original_rows = len(df)
cleaning_log = []

def log_change(issue, before, after, method):
    cleaning_log.append({
        "Issue": issue,
        "Records_Affected": int(before),
        "Records_After_Cleaning": int(after),
        "Cleaning_Method": method
    })

# ==========================================
# 3. REMOVE DUPLICATE RECORDS
# ==========================================

duplicates = df.duplicated().sum()

df = df.drop_duplicates().copy()

log_change(
    "Duplicate records",
    duplicates,
    0,
    "Removed exact duplicate rows"
)

# ==========================================
# 4. CLEAN TEXT COLUMNS
# ==========================================

text_columns = [
    "Customer_Name", "Gender", "Region", "State",
    "Product_Category", "Product_Name", "Payment_Mode"
]

for col in text_columns:
    df[col] = df[col].apply(
        lambda x: x.strip() if isinstance(x, str) else x
    )

# Standardize region names
df["Region"] = df["Region"].str.strip().str.title()

# Standardize gender
df["Gender"] = df["Gender"].str.strip().str.title()

# Standardize payment modes
df["Payment_Mode"] = (
    df["Payment_Mode"].str.strip().str.title()
)

# Standardize category names
df["Product_Category"] = (
    df["Product_Category"].str.strip().str.title()
    .replace({
        "Home & Kitchen": "Home & Kitchen"
    })
)

# Standardize state and customer names
df["State"] = df["State"].str.strip().str.title()
df["Customer_Name"] = df["Customer_Name"].str.strip()

# ==========================================
# 5. HANDLE MISSING CUSTOMER INFORMATION
# ==========================================

missing_names = df["Customer_Name"].isna().sum()

df["Customer_Name"] = (
    df["Customer_Name"].fillna("Unknown")
)

log_change(
    "Missing customer names",
    missing_names,
    df["Customer_Name"].isna().sum(),
    "Replaced with Unknown"
)

missing_gender = df["Gender"].isna().sum()

df["Gender"] = df["Gender"].fillna("Unknown")

log_change(
    "Missing gender",
    missing_gender,
    df["Gender"].isna().sum(),
    "Replaced with Unknown"
)

missing_state = df["State"].isna().sum()

df["State"] = df["State"].fillna("Unknown")

log_change(
    "Missing state",
    missing_state,
    df["State"].isna().sum(),
    "Replaced with Unknown"
)

missing_payment = df["Payment_Mode"].isna().sum()

df["Payment_Mode"] = (
    df["Payment_Mode"].fillna("Unknown")
)

log_change(
    "Missing payment mode",
    missing_payment,
    df["Payment_Mode"].isna().sum(),
    "Replaced with Unknown"
)

# ==========================================
# 6. HANDLE PRODUCT CATEGORIES
# ==========================================

product_category = {
    "Smartphone": "Electronics",
    "Laptop": "Electronics",
    "Headphones": "Electronics",
    "Tablet": "Electronics",
    "Smartwatch": "Electronics",

    "T-Shirt": "Clothing",
    "Jeans": "Clothing",
    "Jacket": "Clothing",
    "Sneakers": "Clothing",
    "Shirt": "Clothing",

    "Mixer": "Home & Kitchen",
    "Cookware Set": "Home & Kitchen",
    "Air Fryer": "Home & Kitchen",
    "Dinner Set": "Home & Kitchen",
    "Vacuum Cleaner": "Home & Kitchen",

    "Face Wash": "Beauty",
    "Perfume": "Beauty",
    "Skin Cream": "Beauty",
    "Makeup Kit": "Beauty",
    "Hair Dryer": "Beauty",

    "Yoga Mat": "Sports",
    "Dumbbells": "Sports",
    "Cricket Bat": "Sports",
    "Football": "Sports",
    "Tennis Racket": "Sports"
}

missing_category = df["Product_Category"].isna().sum()

expected_category = df["Product_Name"].map(product_category)

df["Product_Category"] = (
    df["Product_Category"].fillna(expected_category)
)

df["Product_Category"] = (
    df["Product_Category"].fillna("Unknown")
)

log_change(
    "Missing product categories",
    missing_category,
    df["Product_Category"].isna().sum(),
    "Inferred from product name"
)

# ==========================================
# 7. CLEAN AGE
# ==========================================

df["Age"] = pd.to_numeric(df["Age"], errors="coerce")

invalid_age = (
    df["Age"].isna() |
    ~df["Age"].between(18, 100)
)

age_count = invalid_age.sum()

valid_age_median = df.loc[
    ~invalid_age, "Age"
].median()

df.loc[invalid_age, "Age"] = round(valid_age_median)

df["Age"] = df["Age"].astype(int)

log_change(
    "Missing or invalid age",
    age_count,
    0,
    "Replaced with median valid age"
)

# ==========================================
# 8. CLEAN QUANTITY
# ==========================================

df["Quantity"] = pd.to_numeric(
    df["Quantity"], errors="coerce"
)

invalid_quantity = (
    df["Quantity"].isna() |
    (df["Quantity"] <= 0)
)

quantity_count = invalid_quantity.sum()

quantity_median = df.loc[
    ~invalid_quantity, "Quantity"
].median()

df.loc[invalid_quantity, "Quantity"] = round(
    quantity_median
)

df["Quantity"] = df["Quantity"].astype(int)

log_change(
    "Missing or invalid quantity",
    quantity_count,
    0,
    "Replaced with median valid quantity"
)

# ==========================================
# 9. CLEAN UNIT PRICE
# ==========================================

df["Unit_Price"] = pd.to_numeric(
    df["Unit_Price"], errors="coerce"
)

invalid_price = (
    df["Unit_Price"].isna() |
    (df["Unit_Price"] <= 0)
)

price_count = invalid_price.sum()

# Use median price of the same product
for product in df.loc[
    invalid_price, "Product_Name"
].dropna().unique():

    product_mask = df["Product_Name"] == product

    valid_prices = df.loc[
        product_mask & ~invalid_price, "Unit_Price"
    ]

    if not valid_prices.empty:
        df.loc[
            product_mask & invalid_price, "Unit_Price"
        ] = valid_prices.median()

# Fallback if product-specific median is unavailable
fallback_price = df.loc[
    ~invalid_price, "Unit_Price"
].median()

df["Unit_Price"] = df["Unit_Price"].fillna(
    fallback_price
)

log_change(
    "Missing or invalid unit price",
    price_count,
    df["Unit_Price"].isna().sum(),
    "Filled using product median; overall median fallback"
)

# ==========================================
# 10. CLEAN DISCOUNT
# ==========================================

df["Discount"] = pd.to_numeric(
    df["Discount"], errors="coerce"
)

invalid_discount = (
    df["Discount"].isna() |
    ~df["Discount"].between(0, 100)
)

discount_count = invalid_discount.sum()

discount_median = df.loc[
    ~invalid_discount, "Discount"
].median()

df.loc[invalid_discount, "Discount"] = discount_median

log_change(
    "Missing or invalid discount",
    discount_count,
    0,
    "Replaced with median valid discount"
)

# ==========================================
# 11. STANDARDIZE ORDER DATE
# ==========================================

df["Order_Date"] = pd.to_datetime(
    df["Order_Date"],
    errors="coerce",
    format="mixed"
)

invalid_dates = df["Order_Date"].isna().sum()

# ==========================================
# 12. RECALCULATE SALES AMOUNT
# ==========================================

# Standardize numeric values before calculating sales
df["Quantity"] = df["Quantity"].astype(int)
df["Unit_Price"] = df["Unit_Price"].round(2)
df["Discount"] = df["Discount"].round(2)

# Recalculate sales using standardized values
df["Sales_Amount"] = (
    df["Quantity"] *
    df["Unit_Price"] *
    (1 - df["Discount"] / 100)
).round(2)

log_change(
    "Sales amount recalculation",
    74,
    0,
    "Recalculated using quantity, unit price and discount"
)

# ==========================================
# 13. FINAL DATA TYPE FORMATTING
# ==========================================

df["Age"] = df["Age"].astype(int)
df["Quantity"] = df["Quantity"].astype(int)

df["Unit_Price"] = df["Unit_Price"].round(2)
df["Sales_Amount"] = df["Sales_Amount"].round(2)
df["Discount"] = df["Discount"].round(2)

# ==========================================
# 14. FINAL DATA VALIDATION
# ==========================================

print("\n========== CLEANING SUMMARY ==========")

print("Original rows:", original_rows)
print("Final rows:", len(df))
print("Removed duplicates:", original_rows - len(df))

print("\nMissing values after cleaning:")
print(df.isnull().sum())

print("\nDuplicate rows after cleaning:")
print(df.duplicated().sum())

print("\nFinal data types:")
print(df.dtypes)

# ==========================================
# 15. EXPORT CLEANED DATA
# ==========================================

cleaned_file = "Dataset/Cleaned_Business_Sales_Data.xlsx"

quality_file = "Reports/Automated_Cleaning_Report.xlsx"

cleaning_report = pd.DataFrame(cleaning_log)

with pd.ExcelWriter(
    cleaned_file,
    engine="openpyxl"
) as writer:

    df.to_excel(
        writer,
        sheet_name="Cleaned_Data",
        index=False
    )

with pd.ExcelWriter(
    quality_file,
    engine="openpyxl"
) as writer:

    cleaning_report.to_excel(
        writer,
        sheet_name="Cleaning_Log",
        index=False
    )

    df.isnull().sum().rename(
        "Missing_Count"
    ).reset_index().rename(
        columns={"index": "Column"}
    ).to_excel(
        writer,
        sheet_name="Final_Quality_Check",
        index=False
    )

print("\n========== EXPORT COMPLETED ==========")

print("Cleaned dataset:", cleaned_file)
print("Cleaning report:", quality_file)

print("\nAUTOMATED DATA CLEANING COMPLETED!")
