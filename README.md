# Pay Equity & Salary Range Analysis

A reproducible compensation analysis on a **synthetic** employee dataset (fictional ids only). It builds salary ranges by job architecture, computes compa-ratios, and checks the gender pay gap in the spirit of the **EU Pay Transparency Directive** (Directive (EU) 2023/970). The results go to an Excel workbook that opens in Excel or Google Sheets.

## What it does
1. **Data checks:** duplicates, missing salaries and invalid levels are counted, then removed.
2. **Job architecture and ranges:** 5 job families × 5 levels, defined in a catalog (`data/job_architecture.csv`) with a job title and a level definition for each job. Range = category median ±20% (min / mid / max).
3. **Job architecture governance:** six automatic checks on the catalog and the employee data:
   - every employee maps to a job in the catalog
   - each employee's level name matches the catalog (catches titles not updated after a promotion)
   - empty jobs (nobody in them: is the job still needed?)
   - thin jobs (fewer than 5 people: no range and no gap report possible, consider merging)
   - the midpoint rises 10–35% from one level to the next
   - the overlap between neighbouring ranges is 50% or less (above that, a promotion can bring little or no pay increase)

   The 10–35% and 50% limits are this project's own rules, not legal standards; each company sets its own. They are constants at the top of `pay_analysis.py`.
4. **Compa-ratio:** salary ÷ range midpoint for each employee, with a list of employees below or above their range.
5. **Gender pay gap:**
   - **Unadjusted:** mean and median gap, company-wide and for each category of "work of equal value" (job family × level). A category is flagged for a **joint pay assessment** when the gap is **5% or more**, the directive's threshold.
   - **Adjusted:** a log-salary regression that controls for job family, level, tenure, performance and location. The gender coefficient gives the gap that the job and profile do not explain, with a 95% confidence interval.
6. **Confidentiality:** no pay statistic is shown for a group of fewer than 5 people.
7. **Plain-English guide:** the first tab of the workbook explains the key results, the key terms (compa-ratio, range overlap, adjusted gap, joint pay assessment...) and each tab, for readers who are not analysts. It is rewritten with the new numbers on every run.

## Result on the synthetic data (a 4% gap was hidden in the data on purpose)
| Check | Result |
| --- | --- |
| Rows / used after checks | 261 / 258 (1 duplicate, 1 missing salary, 1 invalid level removed) |
| Company gap (mean / median) | 5.0% / 5.8% |
| Categories flagged (gap of 5% or more) | 6 |
| Adjusted gap, women vs men | -6.2% (95% CI -7.8% to -4.5%) |
| Employees outside their range | 3 |
| Governance checks needing action | 6 of 6: 1 employee not in the catalog (level 7), 1 wrong level name, 1 empty job, 3 thin jobs, 1 midpoint step out of bounds, 12 ranges overlapping more than 50% |

With ranges at ±20% and about 22% between levels, most neighbouring ranges overlap more than 50%. Narrowing the ranges to ±15% (`RANGE_SPREAD = 0.15`) brings this down to 4.

The adjusted gap recovers the hidden one; it is a bit larger because noise was also added. On real data, a significant adjusted gap is a signal to investigate, not proof of discrimination on its own.

## Run
```bash
pip install pandas numpy statsmodels openpyxl
python src/generate_employees.py
python src/pay_analysis.py           # writes output/pay_analysis.xlsx (9 tabs, starting with 'Guide')
```
Rerunning the script refreshes every tab, so the recurring analysis is automated.

## Ideas to extend
- Set ranges from market survey data (P25 / P50 / P75) instead of internal medians.
- Add bonus and equity to analyse the total compensation package.
- Use an LLM to draft the plain-language explanation of each employee's range (pay transparency letters).
