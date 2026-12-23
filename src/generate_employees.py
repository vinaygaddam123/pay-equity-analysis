"""Synthetic employee dataset for a deep-tech startup (fictional people, ids only).

Run: python src/generate_employees.py
"""
import os

import numpy as np
import pandas as pd

rng = np.random.default_rng(42)
FAMILIES = {               # job family -> base salary at level 1 (EUR / year)
    "Quantum Hardware": 48000, "Software Engineering": 46000, "Theory & Research": 50000,
    "Operations": 38000, "People & Finance": 37000,
}
LEVELS = {1: "Junior", 2: "Intermediate", 3: "Senior", 4: "Lead", 5: "Principal"}

rows = []
for i in range(1, 261):
    fam = rng.choice(list(FAMILIES), p=[0.28, 0.27, 0.2, 0.13, 0.12])
    level = int(rng.choice([1, 2, 3, 4, 5], p=[0.25, 0.32, 0.25, 0.13, 0.05]))
    gender = rng.choice(["F", "M"], p=[0.32, 0.68])
    tenure = round(float(rng.uniform(0, 7)), 1)
    perf = int(rng.choice([1, 2, 3, 4], p=[0.1, 0.5, 0.3, 0.1]))
    base = FAMILIES[fam] * (1.22 ** (level - 1))
    salary = base * (1 + 0.012 * tenure + 0.02 * (perf - 2)) * rng.normal(1, 0.06)
    if gender == "F":
        salary *= 0.96                     # a hidden 4% gap, for the analysis to find
    rows.append({"employee_id": f"E{i:04d}", "job_family": fam, "level": level,
                 "level_name": LEVELS[level], "gender": gender, "tenure_years": tenure,
                 "performance": perf, "location": rng.choice(["Paris", "Paris", "Paris", "Boston"]),
                 "base_salary_eur": int(round(salary, -2))})

df = pd.DataFrame(rows)
for idx, factor in [(40, 0.7), (88, 1.45), (150, 0.72)]:   # a few people paid far outside their range
    df.loc[idx, "base_salary_eur"] = int(round(df.loc[idx, "base_salary_eur"] * factor, -2))
df.loc[5, "base_salary_eur"] = None                      # missing salary
df.loc[17, "level"] = 7                                   # invalid level
lv = df.loc[60, "level"]                                  # wrong level name (a job title not updated after a promotion)
df.loc[60, "level_name"] = LEVELS[lv % 5 + 1]
df = pd.concat([df, df.iloc[[30]]], ignore_index=True)   # duplicate employee
os.makedirs("data", exist_ok=True)
df.to_csv("data/employees.csv", index=False)
print(f"Wrote {len(df)} rows to data/employees.csv")
