# Project 4: HR Workforce Attrition & Compensation Analytics (Excel + Interactive Dashboard)

**Stack:** Microsoft Excel (Formula-Driven Model, `COUNTIFS`/`SUMIFS`/`AVERAGEIFS`, `INDEX`/`MATCH`, Data Validation, Conditional Formatting, Native Charts) | Interactive HTML Dashboard | Python (`openpyxl`, `Pandas`, `Matplotlib`)

---

## 1. What This Project Is About
An **HR people-analytics and attrition risk project** covering **1,525 raw employee records** across 5 departments (`Engineering`, `Sales`, `Operations`, `Finance`, `Human Resources`) and 3 locations (`Bengaluru`, `Gandhinagar`, `Mumbai`). It transforms a messy HR export into an audited **5-sheet Excel workbook** (`HR_Workforce_Attrition_Interactive_Dashboard.xlsx`) with live formulas, interactive dropdown filters, native Excel charts, and an interactive HTML companion dashboard.

---

## 2. Problems in This Situation
HR teams maintaining employee headcount and exit logs in spreadsheets face major blind spots:
1. **Severe Spreadsheet Corruption:** The raw HR dump contained `55` duplicate `Employee_ID` rows, `342` department casing/whitespace variants, `305` city spelling errors (`bangalore`, `gandinagar`, `BOMBAY`), `340` currency-formatted salary strings (`₹` / `INR`), `8` impossible negative salaries, `8` invalid ages (`<18` or `>70`), `1,024` mixed date strings, `225` boolean variants (`Y`/`yes`/`N`/`no`), and `12` missing satisfaction scores.
2. **Unquantified Attrition Cost & Risk Drivers:** Leadership saw employee exits but didn't know the financial replacement exposure or which operational factors (overtime, low tenure, department pressure) triggered resignations.

---

## 3. Solution Implemented in That Situation
Delivered a self-serve Excel analytics workbook + HTML executive view with full auditability (`5_Raw_Dirty_Data` → `3_Cleaned_Data` → `2_KPI_Summary_Model` → `1_Executive_Dashboard`):
- **100% Audited Cleaning (`1,525` → `1,470` unique employees):** Eliminated all `55` duplicates, standardized every categorical/date/boolean column, parsed currency text, corrected negative salaries, and imputed outliers/blanks using job-level and department medians.
- **Financial & Attrition Baseline:** Quantified **30.8%** overall attrition (**453** exits out of **1,470** staff; **₹76,683** average monthly salary) and **₹19.83 Cr** (`₹19,82,64,000`) in estimated 6-month replacement cost exposure.
- **Key Risk Drivers Exposed:**
  - **Overtime Multiplier:** Overtime staff churn at **47.1%** vs **23.7%** for non-overtime staff (**1.99x** risk multiplier).
  - **Department & Tenure Hotspots:** **Sales** has the highest attrition at **38.8%** (**135** exits) vs **Human Resources** at **21.2%**, while employees with **<1 Year** tenure resign at **42.4%**.

---

## 4. Step-by-Step Path Taken to Solve It
1. **Anomaly Profiling (`scripts/build_hr_workbook.py`):** Measured exact dirty-record counts across duplicates, strings, currencies, negatives, dates, and nulls before transformation (`4_Data_Cleaning_Audit`).
2. **Deterministic Normalization & Imputation:** Deduplicated `Employee_ID`, normalized strings via canonical alias maps, extracted numeric salary integers, preserved ISO dates safely, imputed age outliers by `Job_Level` median and missing satisfaction by `Department` median, and exported `clean_hr_employees.csv`.
3. **Excel Formula Layer (`3_Cleaned_Data` & `2_KPI_Summary_Model`):** Added dynamic Excel columns (`Tenure_Band`, `Salary_Band`, `Attrition_Flag`, `Est_Replacement_Cost_INR`) and `COUNTIFS`/`SUMIFS`/`AVERAGEIFS` summary tables bound to interactive dashboard dropdowns (`Department` in `C4`, `Location` in `F4`).
4. **Executive Dashboard & Companion Outputs:** Built native Excel Bar & Doughnut charts, Conditional Formatting heat scales/data bars, an interactive HTML dashboard (`outputs/dashboard.html`), and a high-res preview (`outputs/dashboard_preview.png`).

---

## 5. Interactive Outputs & How to Run
- **Excel Workbook:** [outputs/HR_Workforce_Attrition_Interactive_Dashboard.xlsx](outputs/HR_Workforce_Attrition_Interactive_Dashboard.xlsx) (interactive dropdowns in `C4` & `F4`)
- **Interactive Web Dashboard:** [outputs/dashboard.html](outputs/dashboard.html)

![Dashboard Preview](outputs/dashboard_preview.png)

```bash
python scripts/build_hr_workbook.py
```
