
import pandas as pd
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt

# Project paths
BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "outputs" / "advanced_employee_analysis.xlsx"
VISUAL_DIR = BASE_DIR / "visualizations"
OUTPUT_DIR = BASE_DIR / "outputs"

OUTPUT_DIR.mkdir(exist_ok=True)

# Load analyzed data
df = pd.read_excel(DATA_FILE)

# Create Word document
doc = Document()

# Title
doc.add_heading(
    "EMPLOYEE DATA ANALYTICS PROJECT",
    0
)

doc.add_paragraph(
    "A Python-Based Employee Workforce and Salary Analysis"
)

doc.add_paragraph(
    "Tools: Python, Pandas, NumPy, Matplotlib, Seaborn"
)

# 1. Introduction
doc.add_heading("1. Introduction", level=1)

doc.add_paragraph(
    "This project analyzes employee information to understand "
    "salary distribution, workforce composition, age patterns "
    "and geographical distribution."
)

# 2. Dataset
doc.add_heading("2. Dataset Description", level=1)

doc.add_paragraph(
    f"The dataset contains {len(df)} employee records "
    "and five original attributes."
)

for column in [
    "Employee Name", "DOB", "City", "Salary", "Gender"
]:
    doc.add_paragraph(column, style="List Bullet")

# 3. Data Cleaning
doc.add_heading("3. Data Cleaning", level=1)

doc.add_paragraph(
    "The following cleaning operations were performed:"
)

for item in [
    "Converted DOB into datetime format.",
    "Converted Salary into numeric format.",
    "Removed unnecessary whitespace.",
    "Standardized gender values.",
    "Checked missing values and duplicate records."
]:
    doc.add_paragraph(item, style="List Bullet")

# 4. Exploratory Data Analysis
doc.add_heading("4. Exploratory Data Analysis", level=1)

doc.add_paragraph(
    f"Average salary: {df['Salary'].mean():,.2f}"
)

doc.add_paragraph(
    f"Median salary: {df['Salary'].median():,.2f}"
)

doc.add_paragraph(
    f"Highest salary: {df['Salary'].max():,.0f}"
)

doc.add_paragraph(
    f"Lowest salary: {df['Salary'].min():,.0f}"
)

# 5. Business Analysis
doc.add_heading("5. Business Analysis", level=1)

city_summary = df.groupby("City")["Salary"].mean()

doc.add_paragraph(
    f"Highest average salary city: {city_summary.idxmax()}"
)

doc.add_paragraph(
    f"Lowest average salary city: {city_summary.idxmin()}"
)

doc.add_paragraph(
    f"Age and salary correlation: "
    f"{df['Age'].corr(df['Salary']):.3f}"
)

# 6. Visualizations
doc.add_heading("6. Data Visualizations", level=1)

chart_files = [
    "salary_distribution.png",
    "gender_distribution.png",
    "employees_by_city.png",
    "salary_by_gender.png",
    "age_vs_salary.png",
    "correlation_heatmap.png"
]

for chart in chart_files:
    chart_path = VISUAL_DIR / chart

    if chart_path.exists():
        doc.add_heading(
            chart.replace("_", " ").replace(".png", "").title(),
            level=2
        )
        doc.add_picture(
            str(chart_path),
            width=Inches(5.8)
        )

# 7. Recommendations
doc.add_heading("7. Recommendations", level=1)

recommendations = [
    "Review salary distribution across different cities.",
    "Consider job roles and experience when comparing salaries.",
    "Use employee segmentation to support workforce planning.",
    "Collect additional employee information for deeper analysis.",
    "Use dashboards for continuous workforce monitoring."
]

for recommendation in recommendations:
    doc.add_paragraph(
        recommendation,
        style="List Bullet"
    )

# 8. Conclusion
doc.add_heading("8. Conclusion", level=1)

doc.add_paragraph(
    "The project demonstrates how Python-based data analytics "
    "can transform employee records into meaningful insights. "
    "The analysis identifies salary patterns, workforce "
    "distribution and relationships between variables."
)

# Save report
report_path = OUTPUT_DIR / "Employee_Data_Analytics_Report.docx"

doc.save(report_path)

print("\nREPORT GENERATED SUCCESSFULLY!")
print("Saved at:", report_path)
