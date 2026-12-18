
import pandas as pd
from pathlib import Path

# Project directory
BASE_DIR = Path(__file__).resolve().parent

# Excel file location
file_path = BASE_DIR / "data" / "Assignment 1.xlsx"

# Check whether file exists
if not file_path.exists():
    print("ERROR: Excel file not found!")
    print("Expected location:", file_path)
    raise SystemExit

# Read Excel workbook
excel = pd.ExcelFile(file_path)

print("\n========== EXCEL WORKBOOK ==========")
print("Available sheets:", excel.sheet_names)

# Read the first worksheet
df = pd.read_excel(file_path, sheet_name=0)

# Remove completely empty rows only
df = df.dropna(how="all")

# Dataset preview
print("\n========== EMPLOYEE DATASET ==========")
print(df.head(10).to_string(index=False))

# Dataset dimensions
print("\n========== DATASET DIMENSIONS ==========")
print("Total rows:", df.shape[0])
print("Total columns:", df.shape[1])

# Column names
print("\n========== COLUMN NAMES ==========")
print(df.columns.tolist())

# Data types
print("\n========== DATA TYPES ==========")
print(df.dtypes)

# Dataset information
print("\n========== DATASET INFORMATION ==========")
df.info()

# Missing values
print("\n========== MISSING VALUES ==========")
print(df.isnull().sum())

# Duplicate records
print("\n========== DUPLICATE RECORDS ==========")
print("Total duplicates:", df.duplicated().sum())

print("\n========== DATASET LOADED SUCCESSFULLY ==========")
