
import pandas as pd
import numpy as np

print("Python program is running successfully!")

# Load raw dataset
file_path = "Dataset/Business_Sales_Raw_Data.xlsx"

df = pd.read_excel(file_path, sheet_name="Raw_Data")

# Dataset overview
print("\n========== DATASET OVERVIEW ==========")
print("Total Rows:", df.shape[0])
print("Total Columns:", df.shape[1])

# First five records
print("\n========== FIRST 5 RECORDS ==========")
print(df.head())

# Data types
print("\n========== DATA TYPES ==========")
print(df.dtypes)

# Missing values
print("\n========== MISSING VALUES ==========")
print(df.isnull().sum())

# Duplicate records
print("\n========== DUPLICATE RECORDS ==========")
print("Total Duplicates:", df.duplicated().sum())

# Statistical summary
print("\n========== STATISTICAL SUMMARY ==========")
print(df.describe(include="all"))

print("\nDataset inspection completed!")
