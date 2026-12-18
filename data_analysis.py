
import pandas as pd
from pathlib import Path

# Project paths
BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "data" / "Assignment 1.xlsx"
OUTPUT_DIR = BASE_DIR / "outputs"

OUTPUT_DIR.mkdir(exist_ok=True)

# Load Excel dataset
df = pd.read_excel(INPUT_FILE)

print("========== DATA CLEANING STARTED ==========")

# 1. Remove completely empty rows
df = df.dropna(how="all").copy()

# 2. Clean text columns
text_columns = ["Employee Name", "City", "Gender"]

for column in text_columns:
    df[column] = df[column].astype("string").str.strip()

# 3. Standardize Gender
df["Gender"] = df["Gender"].str.title()

# 4. Convert DOB to datetime
df["DOB"] = pd.to_datetime(
    df["DOB"], errors="coerce"
)

# 5. Convert Salary to numeric
df["Salary"] = pd.to_numeric(
    df["Salary"], errors="coerce"
)

# 6. Check missing values
print("\nMissing values after cleaning:")
print(df.isnull().sum())

# 7. Check duplicate records
print("\nDuplicate records:")
print(df.duplicated().sum())

# 8. Display cleaned dataset
print("\nCleaned Dataset:")
print(df.head())

# 9. Save cleaned Excel file
output_file = OUTPUT_DIR / "cleaned_employee_dataset.xlsx"

df.to_excel(output_file, index=False)

# 10. Save cleaned CSV file
df.to_csv(
    OUTPUT_DIR / "cleaned_employee_dataset.csv",
    index=False
)

print("\n========== DATA CLEANING COMPLETED ==========")
print("Cleaned files saved in:", OUTPUT_DIR)

# ==========================================
# EXPLORATORY DATA ANALYSIS (EDA)
# ==========================================

print("\n========== EXPLORATORY DATA ANALYSIS ==========")

# 1. Salary Statistics
print("\n--- SALARY STATISTICS ---")

print("Average Salary:", df["Salary"].mean())
print("Median Salary:", df["Salary"].median())
print("Maximum Salary:", df["Salary"].max())
print("Minimum Salary:", df["Salary"].min())
print("Standard Deviation:", df["Salary"].std())

# 2. Employee Count
print("\n--- TOTAL EMPLOYEES ---")
print("Total Employees:", len(df))

# 3. Gender Distribution
print("\n--- GENDER DISTRIBUTION ---")
print(df["Gender"].value_counts())

# 4. City Distribution
print("\n--- EMPLOYEES BY CITY ---")
print(df["City"].value_counts())

# 5. Average Salary by City
print("\n--- AVERAGE SALARY BY CITY ---")
print(df.groupby("City")["Salary"].mean().round(2))

# 6. Average Salary by Gender
print("\n--- AVERAGE SALARY BY GENDER ---")
print(df.groupby("Gender")["Salary"].mean().round(2))

# 7. Highest Paid Employees
print("\n--- TOP 5 HIGHEST PAID EMPLOYEES ---")
print(
    df.nlargest(5, "Salary")[
        ["Employee Name", "City", "Salary", "Gender"]
    ]
)

# 8. Lowest Paid Employees
print("\n--- TOP 5 LOWEST PAID EMPLOYEES ---")
print(
    df.nsmallest(5, "Salary")[
        ["Employee Name", "City", "Salary", "Gender"]
    ]
)

print("\n========== EDA COMPLETED ==========")

# ==========================================
# STEP 12: DATA VISUALIZATION
# ==========================================

import matplotlib.pyplot as plt
import seaborn as sns
import numpy as np

from datetime import date

print("\n========== CREATING VISUALIZATIONS ==========")

# Create visualization folder
VISUAL_DIR = BASE_DIR / "visualizations"
VISUAL_DIR.mkdir(exist_ok=True)

# Set chart style
sns.set_theme(style="whitegrid")

# Calculate employee age
today = pd.Timestamp(date.today())
df["Age"] = (
    (today - df["DOB"]).dt.days / 365.2425
).apply(np.floor)

# 1. Salary Distribution Histogram
plt.figure(figsize=(9, 5))

sns.histplot(
    data=df,
    x="Salary",
    bins=12,
    kde=True
)

plt.title("Employee Salary Distribution")
plt.xlabel("Salary")
plt.ylabel("Number of Employees")

plt.savefig(VISUAL_DIR / "salary_distribution.png")
plt.show()
plt.close()


# 2. Gender Distribution Pie Chart
plt.figure(figsize=(7, 5))

gender_counts = df["Gender"].value_counts()

plt.pie(
    gender_counts,
    labels=gender_counts.index,
    autopct="%1.1f%%",
    startangle=90
)

plt.title("Employee Gender Distribution")

plt.savefig(VISUAL_DIR / "gender_distribution.png")
plt.show()
plt.close()


# 3. Employee Count by City
plt.figure(figsize=(9, 5))

sns.countplot(
    data=df,
    x="City",
    order=df["City"].value_counts().index
)

plt.title("Employee Distribution by City")
plt.xlabel("City")
plt.ylabel("Employee Count")
plt.xticks(rotation=30)

plt.savefig(VISUAL_DIR / "employees_by_city.png")
plt.show()
plt.close()


# 4. Salary Comparison by Gender
plt.figure(figsize=(8, 5))

sns.boxplot(
    data=df,
    x="Gender",
    y="Salary"
)

plt.title("Salary Distribution by Gender")
plt.xlabel("Gender")
plt.ylabel("Salary")

plt.savefig(VISUAL_DIR / "salary_by_gender.png")
plt.show()
plt.close()


# 5. Age vs Salary
plt.figure(figsize=(9, 5))

sns.scatterplot(
    data=df,
    x="Age",
    y="Salary",
    hue="Gender"
)

plt.title("Relationship Between Age and Salary")
plt.xlabel("Age")
plt.ylabel("Salary")

plt.savefig(VISUAL_DIR / "age_vs_salary.png")
plt.show()
plt.close()


# 6. Correlation Heatmap
plt.figure(figsize=(7, 5))

correlation = df[["Age", "Salary"]].corr()

sns.heatmap(
    correlation,
    annot=True,
    cmap="coolwarm",
    fmt=".2f"
)

plt.title("Age and Salary Correlation")

plt.savefig(VISUAL_DIR / "correlation_heatmap.png")
plt.show()
plt.close()


print("\n========== VISUALIZATIONS COMPLETED ==========")
print("Charts saved inside:", VISUAL_DIR)

# ==========================================
# STEP 13: ADVANCED DATA ANALYSIS
# ==========================================

print("\n========== ADVANCED DATA ANALYSIS ==========")

# 1. Salary Segmentation
def categorize_salary(salary):
    if salary < 25000:
        return "Red - Below 25000"
    elif salary < 50000:
        return "Yellow - 25000 to 50000"
    elif salary <= 75000:
        return "Blue - 50000 to 75000"
    else:
        return "Green - Above 75000"

df["Salary Category"] = df["Salary"].apply(categorize_salary)

print("\n--- SALARY SEGMENTATION ---")
print(df["Salary Category"].value_counts())

# 2. Calculate Bonus Amounts
df["Bonus 7%"] = df["Salary"] * 0.07
df["Bonus 13%"] = df["Salary"] * 0.13
df["Bonus 16%"] = df["Salary"] * 0.16

# Salary including bonus
df["Salary With 7% Bonus"] = df["Salary"] + df["Bonus 7%"]
df["Salary With 13% Bonus"] = df["Salary"] + df["Bonus 13%"]
df["Salary With 16% Bonus"] = df["Salary"] + df["Bonus 16%"]

print("\n--- BONUS CALCULATIONS ---")
print(df[[
    "Employee Name",
    "Salary",
    "Bonus 7%",
    "Bonus 13%",
    "Bonus 16%"
]].head(10))

# 3. Fourth Highest Salary
unique_salaries = df["Salary"].dropna().drop_duplicates().sort_values(
    ascending=False
)

print("\n--- FOURTH HIGHEST SALARY ---")
print(unique_salaries.iloc[3])

# 4. Oldest Employee
oldest_employee = df.loc[df["DOB"].idxmin()]

print("\n--- OLDEST EMPLOYEE ---")
print("Name:", oldest_employee["Employee Name"])
print("Date of Birth:", oldest_employee["DOB"])
print("Age:", oldest_employee["Age"])

# 5. Employee Ranking
df["Salary Rank"] = df["Salary"].rank(
    ascending=False,
    method="dense"
)

print("\n--- TOP 10 EMPLOYEES BY SALARY ---")
print(
    df.sort_values("Salary", ascending=False)[
        ["Employee Name", "Salary", "Salary Rank"]
    ].head(10)
)

# 6. City-wise Salary Analysis
print("\n--- CITY-WISE SALARY ANALYSIS ---")

city_analysis = df.groupby("City")["Salary"].agg(
    Employee_Count="count",
    Average_Salary="mean",
    Maximum_Salary="max",
    Minimum_Salary="min"
).round(2)

print(city_analysis)

# 7. Save Advanced Analysis
advanced_file = OUTPUT_DIR / "advanced_employee_analysis.xlsx"

df.to_excel(advanced_file, index=False)

city_analysis.to_csv(
    OUTPUT_DIR / "city_salary_analysis.csv"
)

print("\n========== ADVANCED ANALYSIS COMPLETED ==========")
print("Advanced results saved successfully!")

# ==========================================
# STEP 14: BUSINESS INSIGHTS
# ==========================================

print("\n========== BUSINESS INSIGHTS ==========")

# 1. City with highest average salary
highest_city = city_analysis["Average_Salary"].idxmax()

print("\nHighest Average Salary City:", highest_city)
print("Average Salary:",
      city_analysis.loc[highest_city, "Average_Salary"])

# 2. City with lowest average salary
lowest_city = city_analysis["Average_Salary"].idxmin()

print("\nLowest Average Salary City:", lowest_city)
print("Average Salary:",
      city_analysis.loc[lowest_city, "Average_Salary"])

# 3. City with most employees
largest_city = city_analysis["Employee_Count"].idxmax()

print("\nLargest Workforce City:", largest_city)
print("Employee Count:",
      city_analysis.loc[largest_city, "Employee_Count"])

# 4. Salary category analysis
print("\n--- SALARY CATEGORY DISTRIBUTION ---")
print(df["Salary Category"].value_counts())

# 5. Gender-wise salary comparison
print("\n--- GENDER SALARY COMPARISON ---")
print(df.groupby("Gender")["Salary"].mean())

# 6. Age and salary correlation
correlation_value = df["Age"].corr(df["Salary"])

print("\n--- AGE AND SALARY RELATIONSHIP ---")
print("Correlation:", round(correlation_value, 3))

# 7. Generate insights report
insights = [
    f"Highest average salary city: {highest_city}",
    f"Lowest average salary city: {lowest_city}",
    f"City with most employees: {largest_city}",
    f"Age and salary correlation: {correlation_value:.3f}"
]

insight_file = OUTPUT_DIR / "business_insights.txt"

with open(insight_file, "w", encoding="utf-8") as file:
    file.write("EMPLOYEE DATA ANALYTICS - BUSINESS INSIGHTS\n\n")
    for insight in insights:
        file.write(insight + "\n")

print("\nBusiness insights saved successfully!")
