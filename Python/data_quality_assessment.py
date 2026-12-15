import os

os.makedirs("Reports", exist_ok=True)
import pandas as pd
import numpy as np

# Load raw dataset
df = pd.read_excel(
    "Dataset/Business_Sales_Raw_Data.xlsx",
    sheet_name="Raw_Data"
)

print("========== DATA QUALITY ASSESSMENT ==========")

# 1. Missing values
missing = df.isnull().sum()

print("\n1. MISSING VALUES")
print(missing[missing > 0])

# 2. Duplicate records
duplicates = df.duplicated().sum()

print("\n2. DUPLICATE RECORDS")
print("Duplicate rows:", duplicates)
print("Duplicate Order IDs:", df["Order_ID"].duplicated().sum())

# 3. Invalid numeric values
numeric_columns = ["Age", "Quantity", "Unit_Price", "Discount"]

print("\n3. INVALID NUMERIC VALUES")

invalid_report = {}

for col in numeric_columns:
    values = pd.to_numeric(df[col], errors="coerce")

    invalid = values.isna() & df[col].notna()

    if col == "Age":
        invalid |= values.notna() & ~values.between(18, 100)

    elif col in ["Quantity", "Unit_Price"]:
        invalid |= values.notna() & (values <= 0)

    elif col == "Discount":
        invalid |= values.notna() & ~values.between(0, 100)

    invalid_report[col] = int(invalid.sum())

    print(col, ":", invalid_report[col])

# 4. Inconsistent text values
print("\n4. UNIQUE CATEGORY VALUES")
print(df["Product_Category"].value_counts(dropna=False))

print("\n5. UNIQUE PAYMENT MODES")
print(df["Payment_Mode"].value_counts(dropna=False))

print("\n6. UNIQUE REGION VALUES")
print(df["Region"].value_counts(dropna=False))

# 5. Sales calculation verification
quantity = pd.to_numeric(df["Quantity"], errors="coerce")
price = pd.to_numeric(df["Unit_Price"], errors="coerce")
discount = pd.to_numeric(df["Discount"], errors="coerce")
sales = pd.to_numeric(df["Sales_Amount"], errors="coerce")

expected_sales = quantity * price * (1 - discount / 100)

valid = (
    quantity.notna() &
    price.notna() &
    discount.notna() &
    sales.notna() &
    (quantity > 0) &
    (price > 0) &
    discount.between(0, 100)
)

mismatches = (
    valid &
    ((sales - expected_sales).abs() > 0.01)
)

print("\n7. INCORRECT SALES AMOUNTS")
print("Mismatched sales records:", mismatches.sum())

# 6. Create quality report
missing_report = pd.DataFrame({
    "Column": missing.index,
    "Missing_Count": missing.values
})

invalid_df = pd.DataFrame(
    list(invalid_report.items()),
    columns=["Column", "Invalid_Count"]
)

duplicate_report = pd.DataFrame({
    "Metric": ["Duplicate Rows", "Duplicate Order IDs"],
    "Count": [duplicates, df["Order_ID"].duplicated().sum()]
})

sales_report = pd.DataFrame({
    "Metric": ["Checked Records", "Mismatched Sales Records"],
    "Count": [int(valid.sum()), int(mismatches.sum())]
})

with pd.ExcelWriter(
    "Reports/Data_Quality_Assessment.xlsx",
    engine="openpyxl"
) as writer:

    missing_report.to_excel(
        writer, sheet_name="Missing_Values", index=False
    )

    invalid_df.to_excel(
        writer, sheet_name="Invalid_Numbers", index=False
    )

    duplicate_report.to_excel(
        writer, sheet_name="Duplicates", index=False
    )

    sales_report.to_excel(
        writer, sheet_name="Sales_Check", index=False
    )

print("\nData quality assessment completed!")
print("Report saved in Reports folder.")
