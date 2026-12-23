"""Compensation analysis: data checks, salary ranges by job architecture, compa-ratios,
and a gender pay gap check in the spirit of the EU Pay Transparency Directive.
Writes an Excel workbook (one tab per result) that opens in Excel or Google Sheets.

Run: python src/pay_analysis.py
"""
import os

import numpy as np
import pandas as pd
import statsmodels.formula.api as smf
from openpyxl.styles import Alignment

MIN_GROUP = 5          # confidentiality: never show pay stats for groups under 5 people
GAP_THRESHOLD = 5.0    # EU directive: a gap of 5% or more in a category triggers a joint pay assessment
RANGE_SPREAD = 0.20    # range = midpoint -20% / +20%
STEP_MIN, STEP_MAX = 10.0, 35.0   # governance: expected midpoint increase from one level to the next (%)
OVERLAP_LIMIT = 50.0   # governance: flag two neighbouring levels whose ranges overlap more than this (%)

# ---------- 1. load and check ----------
raw = pd.read_csv("data/employees.csv")
checks = {
    "rows": len(raw),
    "duplicate_employees": int(raw.duplicated("employee_id").sum()),
    "missing_salary": int(raw["base_salary_eur"].isna().sum()),
    "invalid_level": int((~raw["level"].between(1, 5)).sum()),
}
df = (raw.drop_duplicates("employee_id")
         .dropna(subset=["base_salary_eur"])
         .query("level >= 1 and level <= 5")
         .copy())
checks["rows_used"] = len(df)

# ---------- 2. salary ranges by job family x level ----------
grp = df.groupby(["job_family", "level"])
ranges = grp["base_salary_eur"].agg(headcount="count", median="median").reset_index()
ranges["range_min"] = (ranges["median"] * (1 - RANGE_SPREAD)).round(-2)
ranges["range_mid"] = ranges["median"].round(-2)
ranges["range_max"] = (ranges["median"] * (1 + RANGE_SPREAD)).round(-2)
ranges = ranges.drop(columns="median")
small = ranges["headcount"] < MIN_GROUP
ranges.loc[small, ["range_min", "range_mid", "range_max"]] = np.nan   # too few people: no range shown
ranges["note"] = np.where(small, f"fewer than {MIN_GROUP} people: no range computed, to be set by C&B", "")

# ---------- 2b. job architecture governance ----------
# The catalog (data/job_architecture.csv) is the official list of jobs. Here we check that the
# employee data and the salary ranges respect it.
catalog = pd.read_csv("data/job_architecture.csv")
staff = raw.drop_duplicates("employee_id")
mapped = staff.merge(catalog[["job_family", "level", "level_name"]], on=["job_family", "level"],
                     how="left", suffixes=("", "_catalog"), indicator=True)
not_in_catalog = mapped.loc[mapped["_merge"] == "left_only", "employee_id"].tolist()
wrong_name = mapped.loc[(mapped["_merge"] == "both")
                        & (mapped["level_name"] != mapped["level_name_catalog"]), "employee_id"].tolist()

# one row per catalog job: headcount, range, and how it compares with the level below
architecture = catalog.merge(ranges.drop(columns="note"), on=["job_family", "level"], how="left")
architecture["headcount"] = architecture["headcount"].fillna(0).astype(int)
below = architecture.groupby("job_family")[["range_min", "range_mid", "range_max"]].shift(1)  # same family, level - 1
architecture["step_from_level_below_pct"] = (100 * (architecture["range_mid"] / below["range_mid"] - 1)).round(1)
architecture["overlap_with_level_below_pct"] = (
    100 * (below["range_max"] - architecture["range_min"]) / (below["range_max"] - below["range_min"])).round(1)
step = architecture["step_from_level_below_pct"]
is_empty = architecture["headcount"] == 0
is_thin = architecture["headcount"].between(1, MIN_GROUP - 1)
is_bad_step = step.notna() & ~step.between(STEP_MIN, STEP_MAX)
is_high_overlap = architecture["overlap_with_level_below_pct"] > OVERLAP_LIMIT
issues = pd.DataFrame({
    "empty: check if this job is still needed": is_empty,
    "thin: consider merging with a neighbouring level": is_thin,
    f"midpoint step outside {STEP_MIN:.0f}-{STEP_MAX:.0f}%": is_bad_step,
    f"overlap above {OVERLAP_LIMIT:.0f}%": is_high_overlap,
})
architecture["status"] = issues.apply(lambda row: "; ".join(row.index[row]) or "ok", axis=1)

empty, thin = architecture[is_empty], architecture[is_thin]
bad_step, high_overlap = architecture[is_bad_step], architecture[is_high_overlap]

def job_names(t):
    return ", ".join(f"{f} L{l}" for f, l in zip(t["job_family"], t["level"]))

governance = pd.DataFrame([
    ("Every employee maps to a job in the catalog", len(not_in_catalog), ", ".join(not_in_catalog)),
    ("Level name matches the catalog", len(wrong_name), ", ".join(wrong_name)),
    ("Catalog jobs with nobody in them", len(empty), job_names(empty)),
    (f"Jobs with fewer than {MIN_GROUP} people (no range, no gap report)", len(thin), job_names(thin)),
    (f"Midpoint rises {STEP_MIN:.0f}-{STEP_MAX:.0f}% from the level below", len(bad_step), job_names(bad_step)),
    (f"Overlap with the level below is {OVERLAP_LIMIT:.0f}% or less", len(high_overlap), job_names(high_overlap)),
], columns=["check", "issues_found", "details"])
governance.insert(2, "status", np.where(governance["issues_found"] == 0, "ok", "action needed"))

# ---------- 3. compa-ratio and out-of-range employees ----------
df = df.merge(ranges[["job_family", "level", "range_min", "range_mid", "range_max"]], on=["job_family", "level"])
df["compa_ratio"] = (df["base_salary_eur"] / df["range_mid"]).round(3)
df["position"] = np.select(
    [df["base_salary_eur"] < df["range_min"], df["base_salary_eur"] > df["range_max"]],
    ["below range", "above range"], default="in range")
df.loc[df["range_mid"].isna(), "position"] = "no range (small group)"
out_of_range = df[df["position"].isin(["below range", "above range"])][
    ["employee_id", "job_family", "level", "base_salary_eur", "range_min", "range_max", "compa_ratio", "position"]]

# ---------- 4. gender pay gap ----------
def gap(g):
    f, m = g.loc[g.gender == "F", "base_salary_eur"], g.loc[g.gender == "M", "base_salary_eur"]
    if len(f) < MIN_GROUP or len(m) < MIN_GROUP:
        return pd.Series({"women": len(f), "men": len(m), "mean_gap_pct": np.nan,
                          "median_gap_pct": np.nan, "flag": "too few people to report"})
    mean_gap = 100 * (m.mean() - f.mean()) / m.mean()
    med_gap = 100 * (m.median() - f.median()) / m.median()
    return pd.Series({"women": len(f), "men": len(m), "mean_gap_pct": round(mean_gap, 1),
                      "median_gap_pct": round(med_gap, 1),
                      "flag": "joint pay assessment needed" if max(abs(mean_gap), abs(med_gap)) >= GAP_THRESHOLD else "ok"})

overall = gap(df).to_frame("company").T
by_category = df.groupby(["job_family", "level"]).apply(gap, include_groups=False).reset_index()

# adjusted gap: gender effect after controlling for family, level, tenure, performance, location
model = smf.ols("np.log(base_salary_eur) ~ C(gender, Treatment('M')) + C(job_family) + C(level)"
                " + tenure_years + C(performance) + C(location)", data=df).fit()
coef = model.params["C(gender, Treatment('M'))[T.F]"]
ci = model.conf_int().loc["C(gender, Treatment('M'))[T.F]"]
adjusted = pd.DataFrame([{
    "adjusted_gap_pct (women vs men)": round(100 * (np.exp(coef) - 1), 1),
    "95% CI low": round(100 * (np.exp(ci[0]) - 1), 1),
    "95% CI high": round(100 * (np.exp(ci[1]) - 1), 1),
    "p_value": round(model.pvalues["C(gender, Treatment('M'))[T.F]"], 4),
    "r_squared": round(model.rsquared, 3),
}])

# ---------- 5. plain-English guide (educational content, rewritten with fresh numbers on every run) ----------
adj = adjusted.iloc[0]
company = overall.iloc[0]
flagged = int((by_category["flag"] == "joint pay assessment needed").sum())
reportable = int(by_category["mean_gap_pct"].notna().sum())
open_actions = int((governance["status"] != "ok").sum())
guide = pd.DataFrame([
    ("THIS RUN", f"{checks['rows_used']} of {checks['rows']} employee rows were used after the data checks."),
    ("THIS RUN", f"{len(out_of_range)} employees are paid outside their salary range (see 'Out of range')."),
    ("THIS RUN", f"Women earn {company['mean_gap_pct']}% less than men on average (median: {company['median_gap_pct']}%)."),
    ("THIS RUN", f"{flagged} of the {reportable} job categories large enough to report have a gap of {GAP_THRESHOLD:.0f}% or more."),
    ("THIS RUN", f"For the same job, level, tenure, performance and location, women earn {abs(adj.iloc[0])}% "
                 f"{'less' if adj.iloc[0] < 0 else 'more'} than men "
                 f"(95% confidence interval {adj['95% CI low']}% to {adj['95% CI high']}%)."),
    ("THIS RUN", f"{open_actions} of {len(governance)} job architecture checks need action (see 'Governance')."),
    ("KEY TERM", "Job architecture: the official list of jobs, grouped into job families (type of work) and levels "
                 "(size of the job). Every employee should sit in exactly one job of this list."),
    ("KEY TERM", f"Salary range: the pay band for a job. Midpoint = typical pay; min and max = midpoint "
                 f"-{RANGE_SPREAD:.0%} and +{RANGE_SPREAD:.0%}."),
    ("KEY TERM", "Compa-ratio: salary divided by the range midpoint. 1.00 = at the midpoint, 0.90 = 10% below, 1.10 = 10% above."),
    ("KEY TERM", "Range overlap: how much of a level's range is shared with the level below it. A large overlap means a "
                 "promotion may bring little or no pay increase."),
    ("KEY TERM", "Unadjusted gap: the simple difference between men's and women's pay, all jobs mixed together."),
    ("KEY TERM", "Adjusted gap: the difference that remains for people in the same job with the same profile. "
                 "A significant adjusted gap is a signal to investigate, not proof of discrimination on its own."),
    ("KEY TERM", f"Joint pay assessment: under the EU Pay Transparency Directive, a gap of {GAP_THRESHOLD:.0f}% or more in a "
                 "category that the employer cannot explain by objective, gender-neutral criteria must be reviewed with "
                 "employee representatives."),
    ("KEY TERM", f"Confidentiality: no pay figure is shown for a group of fewer than {MIN_GROUP} people, "
                 "so nobody's salary can be guessed."),
    ("TAB", "Data checks: rows removed before the analysis, and why."),
    ("TAB", "Job architecture: the catalog of jobs with headcount, salary range, step and overlap vs the level below."),
    ("TAB", "Governance: the architecture checks, with the employees or jobs that need action."),
    ("TAB", "Salary ranges / Out of range: the bands, and the people outside them."),
    ("TAB", "Gap - company / by category / adjusted: the three views of the gender pay gap."),
], columns=["type", "text"])

# ---------- 6. write the workbook ----------
os.makedirs("output", exist_ok=True)   # the folder is not in git, so create it if missing
with pd.ExcelWriter("output/pay_analysis.xlsx", engine="openpyxl") as xl:
    guide.to_excel(xl, sheet_name="Guide", index=False)
    pd.DataFrame([checks]).T.rename(columns={0: "value"}).to_excel(xl, sheet_name="Data checks")
    architecture.to_excel(xl, sheet_name="Job architecture", index=False)
    governance.to_excel(xl, sheet_name="Governance", index=False)
    ranges.to_excel(xl, sheet_name="Salary ranges", index=False)
    out_of_range.to_excel(xl, sheet_name="Out of range", index=False)
    overall.to_excel(xl, sheet_name="Gap - company")
    by_category.to_excel(xl, sheet_name="Gap - by category", index=False)
    adjusted.to_excel(xl, sheet_name="Gap - adjusted", index=False)
    for ws in xl.book.worksheets:          # readable column widths
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(12, min(40, max(len(str(c.value or "")) for c in col) + 2))
    for name, column in [("Guide", "B"), ("Governance", "D"), ("Job architecture", "E"), ("Job architecture", "L")]:
        ws = xl.book[name]                  # long text: wide column, wrapped lines
        ws.column_dimensions[column].width = 90 if name == "Guide" else 60
        for cell in ws[column]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")

print("Data checks:", checks)
print("\nJob architecture governance:\n", governance[["check", "issues_found", "status"]].to_string(index=False))
print("\nCompany gap:\n", overall.to_string())
print("\nCategories flagged:\n", by_category[by_category.flag != "ok"].to_string(index=False))
print("\nAdjusted gap:\n", adjusted.to_string(index=False))
print(f"\nEmployees out of range: {len(out_of_range)}")
print("Saved output/pay_analysis.xlsx")
