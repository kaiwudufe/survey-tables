"""Simulate a 30-row survey dataset and demo `survey_tables` exports."""

from pathlib import Path

import numpy as np
import pandas as pd

from survey_tables import crosstable_three_line_table, frequency_three_line_table

# Paths requested by the user
data_folder = "d:/survey_dataset/"
report_folder = "d:/survey_dataset/report/"

Path(data_folder).mkdir(parents=True, exist_ok=True)
Path(report_folder).mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Simulate 30 rows with balanced categorical categories
# ---------------------------------------------------------------------------
rng = np.random.default_rng(2026)
n = 30


def shuffled(values):
    return rng.permutation(np.array(values))


df = pd.DataFrame({
    "respondent_id": [f"R{i:02d}" for i in range(1, n + 1)],
    "yn": shuffled([1] * 15 + [2] * 15),
    "gender": shuffled([1] * 14 + [2] * 16),
    "degree2": shuffled([1] * 10 + [2] * 10 + [3] * 10),
    "major": shuffled([1, 2, 3, 4, 5] * 6),
    "income": shuffled([1, 2, 3, 4, 5] * 6),
    "tourism_times": shuffled([1, 2, 3, 4, 5] * 6),
    "adventure_persons": shuffled([1] * 8 + [2] * 8 + [3] * 7 + [4] * 7),
})

value_labels = {
    "yn": {1: "Participated", 2: "Not participated"},
    "gender": {1: "Male", 2: "Female"},
    "degree2": {1: "Bachelor", 2: "Master", 3: "Doctoral"},
    "major": {
        1: "Tourism Management",
        2: "Hospitality Management",
        3: "Business Administration",
        4: "Geography",
        5: "Other",
    },
    "income": {
        1: "< 3000 CNY",
        2: "3000-4999 CNY",
        3: "5000-7999 CNY",
        4: "8000-11999 CNY",
        5: ">= 12000 CNY",
    },
    "tourism_times": {
        1: "0 times",
        2: "1-2 times",
        3: "3-4 times",
        4: "5-6 times",
        5: "7+ times",
    },
    "adventure_persons": {
        1: "Alone",
        2: "1-2 persons",
        3: "3-5 persons",
        4: "6+ persons",
    },
}

# Save the simulated dataset to data_folder
csv_path = Path(data_folder) / "simulated_survey_30.csv"
xlsx_path = Path(data_folder) / "simulated_survey_30.xlsx"
df.to_csv(csv_path, index=False, encoding="utf-8-sig")
df.to_excel(xlsx_path, index=False)
print(f"Saved data: {csv_path}")
print(f"Saved data: {xlsx_path}")

# Split/validate variable list in report_order
var_list = [
    "gender", "degree2", "major", "income",
    "tourism_times", "adventure_persons",
]

# Frequency table export
freq = frequency_three_line_table(
    df,
    var_list,
    report_folder,
    value_labels=value_labels,
    filename="frequency_table.xlsx",
    show=False,
    language="en",
)

# Crosstab: row variables x column variable `yn`
ct = crosstable_three_line_table(
    df,
    var_list,
    col_var="yn",
    report_folder=report_folder,
    value_labels=value_labels,
    filename="crosstable_yn.xlsx",
    percent="row",
    language="en",
)

print("\nSimulated data (30 rows):")
print(df.to_string(index=False))
print("\nFrequency table preview:")
print(freq.head(10).to_string(index=False))
print("\nCrosstab preview:")
print(ct.to_string(index=False))
