"""
A very simple example: read many Excel files, check them, and combine them.

Run:  python simple_excel_check.py
"""
import os
import pandas as pd

FOLDER = "submissions"

# Step 0: if there is no "submissions" folder yet, create 3 small sample files
if not os.path.exists(FOLDER):
    os.makedirs(FOLDER)
    samples = {
        "KEN": {"Year": [2023, 2024], "Total": [100, 120], "Male": [60, 70], "Female": [40, 50]},
        "UGA": {"Year": [2023, 2024], "Total": [100, 130], "Male": [60, 70], "Female": [40, 50]},   # 2024 total is wrong
        "TZA": {"Year": [2023, 2024], "Total": [100, 120], "Male": [60, 70], "Female": [40, None]}, # blank cell
    }
    for code, data in samples.items():
        pd.DataFrame(data).to_excel(f"{FOLDER}/{code}_template.xlsx", sheet_name="Enrolment", index=False)

all_data = []
problems = []

# Step 1: go through every Excel file in the folder
for file in os.listdir(FOLDER):
    if not file.endswith(".xlsx"):
        continue

    df = pd.read_excel(os.path.join(FOLDER, file), sheet_name="Enrolment")
    df["Country"] = file[:3]   # first 3 letters of the file name

    # Check 1: are there any blank cells?
    if df.isna().any().any():
        problems.append(f"{file}: has blank cells")

    # Check 2: does Total equal Male + Female? (only on complete rows)
    complete = df.dropna()
    for i, row in complete.iterrows():
        if row["Total"] != row["Male"] + row["Female"]:
            problems.append(f"{file}: Excel row {i + 2}: Total does not equal Male + Female")

    all_data.append(df)

# Step 2: combine everything into one table and save the results
combined = pd.concat(all_data, ignore_index=True)
combined.to_csv("combined_data.csv", index=False)
pd.DataFrame({"problem": problems}).to_csv("problems.csv", index=False)

print(f"Read {len(all_data)} files, {len(combined)} rows in total.")
print(f"Found {len(problems)} problem(s):")
for p in problems:
    print(" -", p)
