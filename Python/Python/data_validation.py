
import pandas as pd

file_path = "Dataset/Cleaned_Business_Sales_Data.xlsx"

df = pd.read_excel(file_path, sheet_name="Cleaned_Data")

print("========== FINAL DATA VALIDATION ==========")

print("\n1. DATASET SHAPE")
print("Rows:", df.shape[0])
print("Columns:", df.shape[1])

print("\n2. MISSING VALUES")
print(df.isnull().sum().sum())

print("\n3. DUPLICATE RECORDS")
print(df.duplicated().sum())

print("\n4. INVALID NUMERIC VALUES")
print("Age below 18 or above 100:",
      (~df["Age"].between(18, 100)).sum())

print("Invalid Quantity:",
      (df["Quantity"] <= 0).sum())

print("Invalid Unit Price:",
      (df["Unit_Price"] <= 0).sum())

print("Invalid Discount:",
      (~df["Discount"].between(0, 100)).sum())

print("\n5. SALES AMOUNT VALIDATION")

expected_sales = (
    df["Quantity"] *
    df["Unit_Price"] *
    (1 - df["Discount"] / 100)
).round(2)

print("Mismatched sales records:",
      (df["Sales_Amount"].round(2) != expected_sales).sum())

print("\n6. FINAL VALIDATION COMPLETED!")

mismatch_mask = (
    df["Sales_Amount"].round(2) != expected_sales
)

mismatched_records = df.loc[
    mismatch_mask,
    ["Order_ID", "Quantity", "Unit_Price", "Discount", "Sales_Amount"]
].copy()

mismatched_records["Expected_Sales"] = expected_sales[mismatch_mask]

print("\n7. MISMATCHED SALES DETAILS")
print(mismatched_records.to_string(index=False))

mismatched_records.to_excel(
    "Reports/Sales_Mismatches.xlsx",
    index=False
)

print("\nMismatch details saved in Reports folder.")

mismatch_mask = (
    df["Sales_Amount"].round(2) != expected_sales
)

mismatched_records = df.loc[
    mismatch_mask,
    ["Order_ID", "Quantity", "Unit_Price", "Discount", "Sales_Amount"]
].copy()

mismatched_records["Expected_Sales"] = expected_sales[mismatch_mask]

print("\n7. MISMATCHED SALES DETAILS")
print(mismatched_records.to_string(index=False))

mismatched_records.to_excel(
    "Reports/Sales_Mismatches.xlsx",
    index=False
)

print("\nMismatch details saved in Reports folder.")

mismatch_mask = (
    df["Sales_Amount"].round(2) != expected_sales
)

mismatched_records = df.loc[
    mismatch_mask,
    ["Order_ID", "Quantity", "Unit_Price", "Discount", "Sales_Amount"]
].copy()

mismatched_records["Expected_Sales"] = expected_sales[mismatch_mask]

print("\n7. MISMATCHED SALES DETAILS")
print(mismatched_records.to_string(index=False))

mismatched_records.to_excel(
    "Reports/Sales_Mismatches.xlsx",
    index=False
)

print("\nMismatch details saved in Reports folder.")
