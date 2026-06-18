import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from pathlib import Path
from datetime import datetime

# DATA CLEANING & REPORTING AUTOMATION SYSTEM

print("=" * 60)
print("DATA CLEANING & REPORTING AUTOMATION")
print("=" * 60)


# CREATE PROJECT FOLDERS

INPUT_FOLDER = Path("input")
OUTPUT_FOLDER = Path("output")

INPUT_FOLDER.mkdir(exist_ok=True)
OUTPUT_FOLDER.mkdir(exist_ok=True)

INPUT_FILE = INPUT_FOLDER / "raw_data.csv"

# CREATE SAMPLE DATA IF FILE DOES NOT EXIST

if not INPUT_FILE.exists():

    sample_data = {
        "Name": [
            "John",
            "Alice",
            "John",
            "Bob",
            "Charlie",
            None,
            "David"
        ],
        "Age": [
            25,
            np.nan,
            25,
            30,
            35,
            40,
            28
        ],
        "Salary": [
            50000,
            60000,
            50000,
            np.nan,
            70000,
            80000,
            55000
        ],
        "Department": [
            "IT",
            "hr",
            "IT",
            "Finance",
            None,
            "finance",
            "IT "
        ]
    }

    pd.DataFrame(sample_data).to_csv(INPUT_FILE, index=False)

    print("Sample dataset created.")

# LOAD DATA

df = pd.read_csv(INPUT_FILE)

print("\nOriginal Dataset Shape:")
print(df.shape)

original_rows = len(df)

# DATA QUALITY METRICS BEFORE CLEANING

missing_before = df.isnull().sum().sum()
duplicates_before = df.duplicated().sum()


# REMOVE DUPLICATES

df = df.drop_duplicates()

duplicates_removed = original_rows - len(df)

# HANDLE MISSING VALUES


if "Age" in df.columns:
    df["Age"] = df["Age"].fillna(df["Age"].median())

if "Salary" in df.columns:
    df["Salary"] = df["Salary"].fillna(df["Salary"].mean())

if "Name" in df.columns:
    df["Name"] = df["Name"].fillna("Unknown")

if "Department" in df.columns:
    df["Department"] = df["Department"].fillna("Unknown")

# STANDARDIZE TEXT DATA

for column in df.select_dtypes(include="object").columns:
    df[column] = df[column].astype(str)
    df[column] = df[column].str.strip()
    df[column] = df[column].str.title()

# DATA QUALITY METRICS AFTER CLEANING
missing_after = df.isnull().sum().sum()


# SAVE CLEANED DATA

cleaned_file = OUTPUT_FOLDER / "cleaned_data.csv"

df.to_csv(cleaned_file, index=False)

# SUMMARY STATISTICS

summary = {
    "Metric": [
        "Original Rows",
        "Final Rows",
        "Duplicates Removed",
        "Missing Values Before",
        "Missing Values After",
        "Average Age",
        "Average Salary",
        "Departments Count"
    ],
    "Value": [
        original_rows,
        len(df),
        duplicates_removed,
        missing_before,
        missing_after,
        round(df["Age"].mean(), 2),
        round(df["Salary"].mean(), 2),
        df["Department"].nunique()
    ]
}

summary_df = pd.DataFrame(summary)

# ------------------------------------------------------------
# EXPORT EXCEL REPORT
# ------------------------------------------------------------

report_file = OUTPUT_FOLDER / "automation_report.xlsx"

with pd.ExcelWriter(report_file, engine="openpyxl") as writer:

    df.to_excel(
        writer,
        sheet_name="Cleaned_Data",
        index=False
    )

    summary_df.to_excel(
        writer,
        sheet_name="Summary_Report",
        index=False
    )


# VISUALIZATION 1
# DEPARTMENT DISTRIBUTION


plt.figure(figsize=(8, 5))

dept_counts = df["Department"].value_counts()

dept_counts.plot(kind="bar")

plt.title("Department Distribution")
plt.xlabel("Department")
plt.ylabel("Employee Count")

plt.tight_layout()

dept_chart = OUTPUT_FOLDER / "department_distribution.png"

plt.savefig(dept_chart)

plt.close()


# VISUALIZATION 2
# SALARY DISTRIBUTION


plt.figure(figsize=(8, 5))

plt.hist(df["Salary"], bins=5)

plt.title("Salary Distribution")
plt.xlabel("Salary")
plt.ylabel("Frequency")

plt.tight_layout()

salary_chart = OUTPUT_FOLDER / "salary_distribution.png"

plt.savefig(salary_chart)

plt.close()

# GENERATE TEXT REPORT

text_report = OUTPUT_FOLDER / "report.txt"

with open(text_report, "w") as f:

    f.write("DATA CLEANING & REPORTING AUTOMATION\n")
    f.write("=" * 50 + "\n\n")

    f.write(f"Generated: {datetime.now()}\n\n")

    f.write(f"Original Rows: {original_rows}\n")
    f.write(f"Final Rows: {len(df)}\n")
    f.write(f"Duplicates Removed: {duplicates_removed}\n")
    f.write(f"Missing Before: {missing_before}\n")
    f.write(f"Missing After: {missing_after}\n")
    f.write(f"Average Age: {round(df['Age'].mean(),2)}\n")
    f.write(f"Average Salary: {round(df['Salary'].mean(),2)}\n")

# FINAL OUTPUT

print("\n" + "=" * 60)
print("PROJECT EXECUTED SUCCESSFULLY")
print("=" * 60)

print(f"\nCleaned Dataset : {cleaned_file}")
print(f"Excel Report    : {report_file}")
print(f"Text Report     : {text_report}")
print(f"Chart 1         : {dept_chart}")
print(f"Chart 2         : {salary_chart}")

print("\nAutomation Completed Successfully.")