"""Project 4: HR Workforce Attrition & Compensation Analytics (Excel + Interactive Dashboard).

Generates messy raw HR employee data (duplicates, whitespace/case drift, currency-formatted
salary text, inconsistent boolean/date formats, negative/outlier ages & salaries),
executes deterministic Python data cleaning & audit logging, builds a multi-sheet
Excel (.xlsx) workbook with live Excel formulas, Data Validation dropdown filters,
Conditional Formatting, and native Excel Charts, and outputs an interactive HTML
dashboard plus a high-res PNG preview.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
import seaborn as sns


BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / "data_raw"
CLEAN_DIR = BASE_DIR / "data_clean"
OUT_DIR = BASE_DIR / "outputs"

DEPARTMENTS = {
    "Engineering": {"weight": 0.34, "base_sal": 92000, "attr_bias": 0.14},
    "Sales": {"weight": 0.24, "base_sal": 64000, "attr_bias": 0.26},
    "Operations": {"weight": 0.20, "base_sal": 52000, "attr_bias": 0.21},
    "Finance": {"weight": 0.12, "base_sal": 76000, "attr_bias": 0.11},
    "Human Resources": {"weight": 0.10, "base_sal": 58000, "attr_bias": 0.12},
}

LOCATIONS = {
    "Bengaluru": ["Bengaluru", "bangalore", "  BENGALURU ", "Banglore"],
    "Gandhinagar": ["Gandhinagar", "gandinagar", " GANDHINAGAR", "Gandhinagar "],
    "Mumbai": ["Mumbai", "mumbai ", " BOMBAY", "Mumbai  "],
}

JOB_LEVELS = {
    "Junior": 0.62,
    "Mid-Level": 1.00,
    "Senior": 1.48,
    "Lead": 1.95,
}


def generate_raw_hr_data(seed: int = 42) -> pd.DataFrame:
    """Create 1,525 raw HR records with realistic messy spreadsheet issues."""
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    rng = np.random.default_rng(seed)

    n_emp = 1470
    dept_names = list(DEPARTMENTS.keys())
    dept_probs = [DEPARTMENTS[d]["weight"] for d in dept_names]
    loc_names = list(LOCATIONS.keys())
    level_names = list(JOB_LEVELS.keys())
    level_probs = [0.34, 0.38, 0.20, 0.08]

    rows = []
    start_hire = pd.Timestamp("2017-01-01")
    ref_date = pd.Timestamp("2026-12-01")

    for i in range(1, n_emp + 1):
        emp_id = f"EMP{i:04d}"
        dept = str(rng.choice(dept_names, p=dept_probs))
        loc = str(rng.choice(loc_names, p=[0.44, 0.28, 0.28]))
        lvl = str(rng.choice(level_names, p=level_probs))
        gender = str(rng.choice(["Male", "Female", "Non-Binary"], p=[0.57, 0.41, 0.02]))

        age = int(np.clip(round(23 + {"Junior": 2, "Mid-Level": 6, "Senior": 11, "Lead": 15}[lvl] + rng.normal(0, 3)), 21, 59))
        tenure_yrs = round(float(np.clip(rng.exponential(3.2) + {"Junior": 0.3, "Mid-Level": 1.4, "Senior": 3.0, "Lead": 4.2}[lvl], 0.2, 9.8)), 1)
        hire_dt = ref_date - pd.Timedelta(days=int(tenure_yrs * 365))
        if hire_dt < start_hire:
            hire_dt = start_hire + pd.Timedelta(days=int(rng.integers(0, 120)))

        overtime = "Yes" if rng.random() < (0.38 if dept in {"Sales", "Operations"} else 0.26) else "No"
        perf = int(rng.choice([2, 3, 4, 5], p=[0.08, 0.44, 0.34, 0.14]))
        sat = int(rng.choice([1, 2, 3, 4], p=[0.16, 0.24, 0.36, 0.24]))

        base = DEPARTMENTS[dept]["base_sal"] * JOB_LEVELS[lvl]
        sal = int(round(base * rng.uniform(0.86, 1.18) / 500) * 500)

        # Realistic attrition probability driven by overtime, low satisfaction, <2yr tenure & dept
        p_attr = DEPARTMENTS[dept]["attr_bias"]
        if overtime == "Yes":
            p_attr += 0.16
        if sat <= 2:
            p_attr += 0.13
        if tenure_yrs < 1.5:
            p_attr += 0.09
        if sal < base * 0.92:
            p_attr += 0.06
        p_attr = float(np.clip(p_attr, 0.04, 0.68))
        attrition = "Yes" if rng.random() < p_attr else "No"

        # Inject realistic raw spreadsheet anomalies
        raw_dept = dept
        if rng.random() < 0.22:
            raw_dept = str(rng.choice([f" {dept.lower()} ", dept.upper(), f"{dept}  "]))
        raw_loc = str(rng.choice(LOCATIONS[loc])) if rng.random() < 0.28 else loc

        raw_sal: str | int = sal
        if rng.random() < 0.22:
            style = int(rng.integers(0, 3))
            if style == 0:
                raw_sal = f"₹{sal:,}"
            elif style == 1:
                raw_sal = f"INR {sal}"
            else:
                raw_sal = f" {sal:,} "

        raw_ot = str(rng.choice(["Y", "yes", " YES "])) if (overtime == "Yes" and rng.random() < 0.15) else (
            str(rng.choice(["N", "no", " NO"])) if (overtime == "No" and rng.random() < 0.12) else overtime
        )
        raw_attr = str(rng.choice(["Y", "yes"])) if (attrition == "Yes" and rng.random() < 0.10) else attrition

        dstyle = int(rng.integers(0, 3))
        if dstyle == 0:
            raw_hire = hire_dt.strftime("%Y-%m-%d")
        elif dstyle == 1:
            raw_hire = hire_dt.strftime("%d-%m-%Y")
        else:
            raw_hire = hire_dt.strftime("%d %b %Y")

        rows.append({
            "Employee_ID": emp_id,
            "Department": raw_dept,
            "Location": raw_loc,
            "Job_Level": lvl,
            "Gender": gender,
            "Age": age,
            "Hire_Date": raw_hire,
            "Tenure_Years": tenure_yrs,
            "Monthly_Income_INR": raw_sal,
            "Overtime": raw_ot,
            "Job_Satisfaction": sat,
            "Performance_Rating": perf,
            "Attrition": raw_attr,
        })

    df_raw = pd.DataFrame(rows)
    # Inject 16 negative/impossible age/salary outliers + 12 missing Job_Satisfaction blanks
    outlier_idx = rng.choice(len(df_raw), size=16, replace=False)
    for idx in outlier_idx[:8]:
        df_raw.loc[idx, "Monthly_Income_INR"] = -abs(int(re.sub(r"[^\d]", "", str(df_raw.loc[idx, "Monthly_Income_INR"]))))
    for idx in outlier_idx[8:]:
        df_raw.loc[idx, "Age"] = int(rng.choice([14, 15, 145, 199]))

    blank_idx = rng.choice(len(df_raw), size=12, replace=False)
    df_raw.loc[blank_idx, "Job_Satisfaction"] = np.nan

    # Inject 55 duplicate rows
    dups = df_raw.sample(n=55, random_state=seed)
    df_messy = pd.concat([df_raw, dups], ignore_index=True)
    df_messy.to_csv(RAW_DIR / "raw_hr_employees.csv", index=False)
    return df_messy


def clean_hr_data(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Run deterministic cleaning pipeline and compute before/after audit counts."""
    CLEAN_DIR.mkdir(parents=True, exist_ok=True)
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    raw_rows = int(len(df_raw))
    dup_count = int(df_raw.duplicated(subset=["Employee_ID"]).sum())
    df = df_raw.drop_duplicates(subset=["Employee_ID"]).copy()

    # 1. Normalize Department
    dept_variants = int((df["Department"].astype(str) != df["Department"].astype(str).str.strip().str.title()).sum())
    df["Department"] = df["Department"].astype(str).str.strip().str.title()

    # 2. Normalize Location via alias lookup
    loc_map = {alias.strip().lower(): canon for canon, aliases in LOCATIONS.items() for alias in aliases}
    loc_variants = int(df["Location"].apply(lambda x: str(x) != loc_map.get(str(x).strip().lower(), str(x).strip().title())).sum())
    df["Location"] = df["Location"].apply(lambda x: loc_map.get(str(x).strip().lower(), str(x).strip().title()))

    # 3. Clean currency text & negative salaries
    currency_text_rows = int(df["Monthly_Income_INR"].astype(str).str.contains(r"[₹,INR\s]", regex=True).sum())

    def _parse_sal(val) -> tuple[int, bool]:
        s = str(val).strip()
        neg = s.startswith("-")
        digits = re.sub(r"[^\d]", "", s)
        num = int(digits) if digits else 0
        return num, neg

    parsed = df["Monthly_Income_INR"].apply(_parse_sal)
    neg_salaries = int(sum(1 for _, is_neg in parsed if is_neg))
    df["Monthly_Income_INR"] = [num for num, _ in parsed]

    # 4. Fix invalid Age outliers (<18 or >70) using job-level median
    age_outliers = int(((df["Age"] < 18) | (df["Age"] > 70)).sum())
    valid_med_age = df[(df["Age"] >= 18) & (df["Age"] <= 70)].groupby("Job_Level")["Age"].median().to_dict()
    df["Age"] = df.apply(
        lambda r: int(round(valid_med_age[r["Job_Level"]])) if (r["Age"] < 18 or r["Age"] > 70) else int(r["Age"]),
        axis=1,
    )

    # 5. Standardize Hire_Date to ISO YYYY-MM-DD (without misparsing ISO YYYY-MM-DD with dayfirst=True)
    def _parse_date_safe(val: str) -> str:
        s = str(val).strip()
        if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
            return s
        return pd.to_datetime(s, dayfirst=True).strftime("%Y-%m-%d")

    non_iso_dates = int((~df["Hire_Date"].astype(str).str.match(r"^\d{4}-\d{2}-\d{2}$")).sum())
    df["Hire_Date"] = df["Hire_Date"].apply(_parse_date_safe)

    # 6. Standardize Overtime & Attrition booleans to Yes / No
    def _norm_yn(val: str) -> str:
        v = str(val).strip().lower()
        return "Yes" if v in {"y", "yes", "1", "true"} else "No"

    bool_variants = int(
        (~df["Overtime"].astype(str).isin(["Yes", "No"])).sum()
        + (~df["Attrition"].astype(str).isin(["Yes", "No"])).sum()
    )
    df["Overtime"] = df["Overtime"].apply(_norm_yn)
    df["Attrition"] = df["Attrition"].apply(_norm_yn)

    # 7. Impute missing Job_Satisfaction with department median
    missing_sat = int(df["Job_Satisfaction"].isna().sum())
    dept_med_sat = df.groupby("Department")["Job_Satisfaction"].median().to_dict()
    df["Job_Satisfaction"] = df.apply(
        lambda r: int(round(dept_med_sat[r["Department"]])) if pd.isna(r["Job_Satisfaction"]) else int(r["Job_Satisfaction"]),
        axis=1,
    )

    df = df.sort_values("Employee_ID").reset_index(drop=True)
    df.to_csv(CLEAN_DIR / "clean_hr_employees.csv", index=False)

    audit = {
        "raw_rows": raw_rows,
        "clean_rows": int(len(df)),
        "duplicate_employees_removed": dup_count,
        "department_casing_whitespace_fixed": dept_variants,
        "location_typos_normalized": loc_variants,
        "currency_formatted_salaries_parsed": currency_text_rows,
        "negative_salary_signs_fixed": neg_salaries,
        "age_outliers_imputed": age_outliers,
        "non_iso_hire_dates_standardized": non_iso_dates,
        "boolean_variants_normalized": bool_variants,
        "missing_satisfaction_imputed": missing_sat,
    }
    return df, audit


def _style_cell(cell, font=None, fill=None, align=None, border=None, num_format=None):
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    if border:
        cell.border = border
    if num_format:
        cell.number_format = num_format


def build_excel_workbook(df_raw: pd.DataFrame, df_clean: pd.DataFrame, audit: dict) -> Path:
    """Build multi-sheet Excel workbook with dynamic formula controls & native charts."""
    wb = openpyxl.Workbook()
    # Sheet setup
    ws_dash = wb.active
    ws_dash.title = "1_Executive_Dashboard"
    ws_kpi = wb.create_sheet("2_KPI_Summary_Model")
    ws_clean = wb.create_sheet("3_Cleaned_Data")
    ws_audit = wb.create_sheet("4_Data_Cleaning_Audit")
    ws_raw = wb.create_sheet("5_Raw_Dirty_Data")

    # Palette & Styles
    navy_fill = PatternFill("solid", fgColor="1B2A4A")
    slate_fill = PatternFill("solid", fgColor="F1F5F9")
    card_fill = PatternFill("solid", fgColor="FFFFFF")
    accent_fill = PatternFill("solid", fgColor="DBEAFE")
    green_fill = PatternFill("solid", fgColor="D1FAE5")
    thin_side = Side(border_style="thin", color="CBD5E1")
    box_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    f_title = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    f_sub = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    f_sec = Font(name="Calibri", size=11, bold=True, color="1B2A4A")
    f_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    f_body = Font(name="Calibri", size=10, color="1F2937")
    f_kpi_lbl = Font(name="Calibri", size=9, bold=True, color="475569")
    f_kpi_val = Font(name="Calibri", size=15, bold=True, color="1B2A4A")

    # ------------------------------------------------------------------
    # Sheet 5: 5_Raw_Dirty_Data
    # ------------------------------------------------------------------
    raw_headers = list(df_raw.columns)
    ws_raw.append(raw_headers)
    for col_idx in range(1, len(raw_headers) + 1):
        c = ws_raw.cell(1, col_idx)
        _style_cell(c, f_hdr, navy_fill, Alignment(horizontal="center", vertical="center"))
    for row in df_raw.itertuples(index=False):
        ws_raw.append([None if pd.isna(x) else x for x in row])
    ws_raw.freeze_panes = "A2"
    ws_raw.auto_filter.ref = f"A1:{get_column_letter(len(raw_headers))}{len(df_raw)+1}"
    for i, col_name in enumerate(raw_headers, start=1):
        ws_raw.column_dimensions[get_column_letter(i)].width = max(14, len(col_name) + 4)

    # ------------------------------------------------------------------
    # Sheet 3: 3_Cleaned_Data (includes live Excel calculated columns)
    # ------------------------------------------------------------------
    clean_cols = list(df_clean.columns) + ["Tenure_Band", "Salary_Band", "Attrition_Flag", "Est_Replacement_Cost_INR"]
    ws_clean.append(clean_cols)
    for col_idx in range(1, len(clean_cols) + 1):
        c = ws_clean.cell(1, col_idx)
        _style_cell(c, f_hdr, navy_fill, Alignment(horizontal="center", vertical="center"))

    n_clean = len(df_clean)
    for r_idx, row in enumerate(df_clean.itertuples(index=False), start=2):
        ws_clean.append(list(row) + [
            f'=IF(H{r_idx}<1,"<1 Year",IF(H{r_idx}<=3,"1-3 Years",IF(H{r_idx}<=5,"3-5 Years","5+ Years")))',
            f'=IF(I{r_idx}<50000,"<50K",IF(I{r_idx}<=80000,"50K-80K",IF(I{r_idx}<=120000,"80K-1.2L","1.2L+")))',
            f'=IF(M{r_idx}="Yes",1,0)',
            f'=IF(M{r_idx}="Yes",I{r_idx}*6,0)',
        ])
        ws_clean.cell(r_idx, 9).number_format = "₹#,##0"
        ws_clean.cell(r_idx, 17).number_format = "₹#,##0"

    ws_clean.freeze_panes = "A2"
    ws_clean.auto_filter.ref = f"A1:{get_column_letter(len(clean_cols))}{n_clean+1}"
    for i, col_name in enumerate(clean_cols, start=1):
        ws_clean.column_dimensions[get_column_letter(i)].width = max(15, len(col_name) + 3)

    # ------------------------------------------------------------------
    # Sheet 4: 4_Data_Cleaning_Audit
    # ------------------------------------------------------------------
    ws_audit.views.sheetView[0].showGridLines = True
    ws_audit.merge_cells("A1:E1")
    ws_audit["A1"] = "DATA CLEANING AUDIT & EXCEL FORMULA PLAYBOOK"
    _style_cell(ws_audit["A1"], f_title, navy_fill, Alignment(horizontal="left", vertical="center"))
    ws_audit.row_dimensions[1].height = 30

    audit_headers = ["Audit Check / Data Anomaly", "Records Detected & Fixed", "Cleaning Rule Applied", "Excel Formula Equivalent"]
    for c_i, h_txt in enumerate(audit_headers, start=1):
        _style_cell(ws_audit.cell(3, c_i, h_txt), f_hdr, navy_fill, Alignment(horizontal="center", vertical="center"))

    audit_rows = [
        ("Duplicate Employee IDs", audit["duplicate_employees_removed"], "Deduplicated on unique Employee_ID", "=COUNTIF($A$2:A2,A2)>1"),
        ("Department Case & Whitespace", audit["department_casing_whitespace_fixed"], "Trimmed spaces & standardized Title Case", "=TRIM(PROPER(CLEAN(B2)))"),
        ("Location Typos (Bangalore/Gandinagar)", audit["location_typos_normalized"], "Mapped aliases to canonical city names", '=IFERROR(INDEX(CityMap,MATCH(TRIM(LOWER(C2)),AliasList,0)),"Unknown")'),
        ("Currency/Text Salary Strings", audit["currency_formatted_salaries_parsed"], "Stripped ₹, INR, commas -> integer", '=IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(TRIM(I2),"₹",""),"INR ","")),0)'),
        ("Negative Salary Outliers", audit["negative_salary_signs_fixed"], "Converted erroneous negative signs to positive", "=ABS(I2)"),
        ("Impossible Age Outliers (<18 or >70)", audit["age_outliers_imputed"], "Imputed using Job_Level median age", "=IF(OR(F2<18,F2>70), MEDIAN_BY_LEVEL, F2)"),
        ("Mixed Hire Date Formats", audit["non_iso_hire_dates_standardized"], "Standardized DD-MM-YYYY / DD Mon YYYY -> YYYY-MM-DD", '=TEXT(DATEVALUE(G2),"yyyy-mm-dd")'),
        ("Overtime & Attrition Flag Variants", audit["boolean_variants_normalized"], "Mapped Y/yes/1/N/no -> Yes / No", '=IF(OR(UPPER(TRIM(J2))="Y",UPPER(TRIM(J2))="YES"),"Yes","No")'),
        ("Missing Job Satisfaction Scores", audit["missing_satisfaction_imputed"], "Imputed with Department median rating", "=IF(ISBLANK(K2), DEPT_MEDIAN, K2)"),
    ]
    for r_i, row_vals in enumerate(audit_rows, start=4):
        for c_i, v in enumerate(row_vals, start=1):
            c = ws_audit.cell(r_i, c_i, v)
            _style_cell(c, f_body, slate_fill if r_i % 2 == 0 else card_fill, Alignment(vertical="center"), box_border)
        ws_audit.cell(r_i, 2).alignment = Alignment(horizontal="center", vertical="center")

    ws_audit.column_dimensions["A"].width = 34
    ws_audit.column_dimensions["B"].width = 24
    ws_audit.column_dimensions["C"].width = 46
    ws_audit.column_dimensions["D"].width = 58

    # ------------------------------------------------------------------
    # Sheet 2: 2_KPI_Summary_Model (Dynamic COUNTIFS/SUMIFS feeding Dashboard)
    # ------------------------------------------------------------------
    ws_kpi["A1"] = "DYNAMIC KPI SUMMARY MODEL (Linked to Dashboard Dropdowns)"
    _style_cell(ws_kpi["A1"], f_sec)
    dept_crit = "IF('1_Executive_Dashboard'!$C$4=\"All\",\"<>\",'1_Executive_Dashboard'!$C$4)"
    loc_crit = "IF('1_Executive_Dashboard'!$F$4=\"All\",\"<>\",'1_Executive_Dashboard'!$F$4)"
    rng_end = n_clean + 1

    # Table A: By Department (Rows 4..9)
    ws_kpi["A3"] = "Department"
    ws_kpi["B3"] = "Headcount"
    ws_kpi["C3"] = "Exits"
    ws_kpi["D3"] = "Attrition %"
    ws_kpi["E3"] = "Avg Salary"
    for c_i in range(1, 6):
        _style_cell(ws_kpi.cell(3, c_i), f_hdr, navy_fill, Alignment(horizontal="center"))
    for idx, dname in enumerate(DEPARTMENTS.keys(), start=4):
        ws_kpi.cell(idx, 1, dname)
        ws_kpi.cell(idx, 2, f"=COUNTIFS('3_Cleaned_Data'!$B$2:$B${rng_end},A{idx},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit})")
        ws_kpi.cell(idx, 3, f"=COUNTIFS('3_Cleaned_Data'!$B$2:$B${rng_end},A{idx},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit},'3_Cleaned_Data'!$M$2:$M${rng_end},\"Yes\")")
        ws_kpi.cell(idx, 4, f"=IFERROR(C{idx}/B{idx},0)")
        ws_kpi.cell(idx, 5, f"=IFERROR(AVERAGEIFS('3_Cleaned_Data'!$I$2:$I${rng_end},'3_Cleaned_Data'!$B$2:$B${rng_end},A{idx},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit}),0)")
        ws_kpi.cell(idx, 4).number_format = "0.0%"
        ws_kpi.cell(idx, 5).number_format = "₹#,##0"

    # Table B: By Tenure Band (Rows 12..16)
    ws_kpi["A11"] = "Tenure Band"
    ws_kpi["B11"] = "Headcount"
    ws_kpi["C11"] = "Exits"
    ws_kpi["D11"] = "Attrition %"
    for c_i in range(1, 5):
        _style_cell(ws_kpi.cell(11, c_i), f_hdr, navy_fill, Alignment(horizontal="center"))
    for idx, tband in enumerate(["<1 Year", "1-3 Years", "3-5 Years", "5+ Years"], start=12):
        ws_kpi.cell(idx, 1, tband)
        ws_kpi.cell(idx, 2, f"=COUNTIFS('3_Cleaned_Data'!$N$2:$N${rng_end},A{idx},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit})")
        ws_kpi.cell(idx, 3, f"=COUNTIFS('3_Cleaned_Data'!$N$2:$N${rng_end},A{idx},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit},'3_Cleaned_Data'!$M$2:$M${rng_end},\"Yes\")")
        ws_kpi.cell(idx, 4, f"=IFERROR(C{idx}/B{idx},0)")
        ws_kpi.cell(idx, 4).number_format = "0.0%"

    # Table C: Overtime Impact (Rows 19..20)
    ws_kpi["A18"] = "Overtime"
    ws_kpi["B18"] = "Employees"
    ws_kpi["C18"] = "Exits"
    ws_kpi["D18"] = "Attrition %"
    for c_i in range(1, 5):
        _style_cell(ws_kpi.cell(18, c_i), f_hdr, navy_fill, Alignment(horizontal="center"))
    for idx, ot in enumerate(["Yes", "No"], start=19):
        ws_kpi.cell(idx, 1, ot)
        ws_kpi.cell(idx, 2, f"=COUNTIFS('3_Cleaned_Data'!$J$2:$J${rng_end},A{idx},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit})")
        ws_kpi.cell(idx, 3, f"=COUNTIFS('3_Cleaned_Data'!$J$2:$J${rng_end},A{idx},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit},'3_Cleaned_Data'!$M$2:$M${rng_end},\"Yes\")")
        ws_kpi.cell(idx, 4, f"=IFERROR(C{idx}/B{idx},0)")
        ws_kpi.cell(idx, 4).number_format = "0.0%"

    # Table D: Salary Band Exits (Rows 23..26)
    ws_kpi["A22"] = "Salary Band"
    ws_kpi["B22"] = "Active"
    ws_kpi["C22"] = "Exited"
    for c_i in range(1, 4):
        _style_cell(ws_kpi.cell(22, c_i), f_hdr, navy_fill, Alignment(horizontal="center"))
    for idx, sb in enumerate(["<50K", "50K-80K", "80K-1.2L", "1.2L+"], start=23):
        ws_kpi.cell(idx, 1, sb)
        ws_kpi.cell(idx, 2, f"=COUNTIFS('3_Cleaned_Data'!$O$2:$O${rng_end},A{idx},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit},'3_Cleaned_Data'!$M$2:$M${rng_end},\"No\")")
        ws_kpi.cell(idx, 3, f"=COUNTIFS('3_Cleaned_Data'!$O$2:$O${rng_end},A{idx},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit},'3_Cleaned_Data'!$M$2:$M${rng_end},\"Yes\")")

    for i in range(1, 6):
        ws_kpi.column_dimensions[get_column_letter(i)].width = 18

    # ------------------------------------------------------------------
    # Sheet 1: 1_Executive_Dashboard (Interactive Filters + KPIs + Charts)
    # ------------------------------------------------------------------
    ws_dash.views.sheetView[0].showGridLines = False
    ws_dash.merge_cells("B2:M2")
    ws_dash["B2"] = "HR WORKFORCE ATTRITION & COMPENSATION INTERACTIVE DASHBOARD"
    _style_cell(ws_dash["B2"], f_title, navy_fill, Alignment(horizontal="left", vertical="center"))
    ws_dash.row_dimensions[2].height = 34

    ws_dash.merge_cells("B3:M3")
    ws_dash["B3"] = "Use the Filter Dropdowns in C4 & F4 to dynamically slice all KPI cards, summary tables, and charts"
    _style_cell(ws_dash["B3"], f_sub, navy_fill, Alignment(horizontal="left", vertical="center"))
    ws_dash.row_dimensions[3].height = 18

    # Interactive Dropdown Filter Cells (C4 & F4)
    ws_dash["B4"] = "Department:"
    _style_cell(ws_dash["B4"], f_sec, slate_fill, Alignment(horizontal="right", vertical="center"), box_border)
    ws_dash["C4"] = "All"
    _style_cell(ws_dash["C4"], Font(name="Calibri", size=11, bold=True, color="1D4ED8"), accent_fill, Alignment(horizontal="center", vertical="center"), box_border)

    ws_dash["E4"] = "Location:"
    _style_cell(ws_dash["E4"], f_sec, slate_fill, Alignment(horizontal="right", vertical="center"), box_border)
    ws_dash["F4"] = "All"
    _style_cell(ws_dash["F4"], Font(name="Calibri", size=11, bold=True, color="1D4ED8"), accent_fill, Alignment(horizontal="center", vertical="center"), box_border)
    ws_dash.row_dimensions[4].height = 24

    dv_dept = DataValidation(type="list", formula1='"All,Engineering,Sales,Operations,Finance,Human Resources"', allow_blank=False)
    dv_loc = DataValidation(type="list", formula1='"All,Bengaluru,Gandhinagar,Mumbai"', allow_blank=False)
    ws_dash.add_data_validation(dv_dept)
    ws_dash.add_data_validation(dv_loc)
    dv_dept.add("C4")
    dv_loc.add("F4")

    # 5 KPI Cards (Rows 6..7)
    kpis = [
        ("B", "C", "TOTAL HEADCOUNT", f"=COUNTIFS('3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit})", "#,##0"),
        ("D", "E", "EXITED EMPLOYEES", f"=COUNTIFS('3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit},'3_Cleaned_Data'!$M$2:$M${rng_end},\"Yes\")", "#,##0"),
        ("F", "G", "ATTRITION RATE %", "=IFERROR(D7/B7,0)", "0.0%"),
        ("H", "I", "AVG MONTHLY SALARY", f"=IFERROR(AVERAGEIFS('3_Cleaned_Data'!$I$2:$I${rng_end},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit}),0)", "₹#,##0"),
        ("J", "K", "EST. ATTRITION COST (6M)", f"=SUMIFS('3_Cleaned_Data'!$Q$2:$Q${rng_end},'3_Cleaned_Data'!$B$2:$B${rng_end},{dept_crit},'3_Cleaned_Data'!$C$2:$C${rng_end},{loc_crit})", "₹#,##0"),
        ("L", "M", "DATA ROWS CLEANED", f"=COUNTA('3_Cleaned_Data'!$A$2:$A${rng_end})", "#,##0"),
    ]
    ws_dash.row_dimensions[6].height = 18
    ws_dash.row_dimensions[7].height = 28
    for c1, c2, lbl, formula, fmt in kpis:
        ws_dash.merge_cells(f"{c1}6:{c2}6")
        ws_dash.merge_cells(f"{c1}7:{c2}7")
        ws_dash[f"{c1}6"] = lbl
        ws_dash[f"{c1}7"] = formula
        _style_cell(ws_dash[f"{c1}6"], f_kpi_lbl, slate_fill, Alignment(horizontal="center", vertical="center"), box_border)
        _style_cell(ws_dash[f"{c1}7"], f_kpi_val, card_fill, Alignment(horizontal="center", vertical="center"), box_border, fmt)

    # Embedded Department Summary Table on Dashboard (Rows 26..32, Cols B..F) with Conditional Formatting
    ws_dash["B25"] = "DEPARTMENT ATTRITION SCORECARD (Location-Filtered)"
    _style_cell(ws_dash["B25"], f_sec)
    tbl_headers = ["Department", "Headcount", "Exits", "Attrition %", "Avg Monthly Salary"]
    for idx, th in enumerate(tbl_headers, start=2):
        _style_cell(ws_dash.cell(26, idx, th), f_hdr, navy_fill, Alignment(horizontal="center"))
    for offset in range(5):
        r_kpi = 4 + offset
        r_d = 27 + offset
        ws_dash.cell(r_d, 2, f"='2_KPI_Summary_Model'!A{r_kpi}")
        ws_dash.cell(r_d, 3, f"='2_KPI_Summary_Model'!B{r_kpi}")
        ws_dash.cell(r_d, 4, f"='2_KPI_Summary_Model'!C{r_kpi}")
        ws_dash.cell(r_d, 5, f"='2_KPI_Summary_Model'!D{r_kpi}")
        ws_dash.cell(r_d, 6, f"='2_KPI_Summary_Model'!E{r_kpi}")
        for ci in range(2, 7):
            _style_cell(ws_dash.cell(r_d, ci), f_body, card_fill, Alignment(horizontal="center" if ci > 2 else "left"), box_border)
        ws_dash.cell(r_d, 5).number_format = "0.0%"
        ws_dash.cell(r_d, 6).number_format = "₹#,##0"

    ws_dash.conditional_formatting.add(
        "E27:E31",
        ColorScaleRule(start_type="min", start_color="D1FAE5", end_type="max", end_color="FCA5A5")
    )
    ws_dash.conditional_formatting.add(
        "D27:D31",
        DataBarRule(start_type="min", end_type="max", color="3B82F6")
    )

    # Chart 1: Headcount vs Exits by Department
    c1 = BarChart()
    c1.type = "col"
    c1.title = "Headcount vs Exits by Department"
    c1.y_axis.title = "Employees"
    c1.add_data(Reference(ws_kpi, min_col=2, max_col=3, min_row=3, max_row=8), titles_from_data=True)
    c1.set_categories(Reference(ws_kpi, min_col=1, min_row=4, max_row=8))
    c1.width = 14.5
    c1.height = 8.2
    ws_dash.add_chart(c1, "B9")

    # Chart 2: Attrition % by Tenure Band
    c2 = BarChart()
    c2.type = "col"
    c2.title = "Attrition Rate % by Tenure Band"
    c2.y_axis.title = "Attrition %"
    c2.add_data(Reference(ws_kpi, min_col=4, max_col=4, min_row=11, max_row=15), titles_from_data=True)
    c2.set_categories(Reference(ws_kpi, min_col=1, min_row=12, max_row=15))
    c2.legend = None
    c2.width = 14.5
    c2.height = 8.2
    ws_dash.add_chart(c2, "H9")

    # Chart 3: Overtime Attrition Rate % (Doughnut / Bar)
    c3 = BarChart()
    c3.type = "bar"
    c3.title = "Overtime Impact on Attrition (%)"
    c3.add_data(Reference(ws_kpi, min_col=4, max_col=4, min_row=18, max_row=20), titles_from_data=True)
    c3.set_categories(Reference(ws_kpi, min_col=1, min_row=19, max_row=20))
    c3.legend = None
    c3.width = 14.5
    c3.height = 7.5
    ws_dash.add_chart(c3, "H25")

    # Chart 4: Active vs Exited by Salary Band (Below table)
    c4 = BarChart()
    c4.type = "col"
    c4.grouping = "stacked"
    c4.title = "Active vs Exited Employees by Salary Band"
    c4.add_data(Reference(ws_kpi, min_col=2, max_col=3, min_row=22, max_row=26), titles_from_data=True)
    c4.set_categories(Reference(ws_kpi, min_col=1, min_row=23, max_row=26))
    c4.width = 14.5
    c4.height = 7.5
    ws_dash.add_chart(c4, "B34")

    for col_let in ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]:
        ws_dash.column_dimensions[col_let].width = 15 if col_let != "A" else 3

    out_xlsx = OUT_DIR / "HR_Workforce_Attrition_Interactive_Dashboard.xlsx"
    wb.save(out_xlsx)
    return out_xlsx


def build_outputs_and_interactive_html(df_clean: pd.DataFrame, audit: dict) -> dict:
    """Compute exact summary metrics, save PNG preview, and build interactive dashboard.html."""
    df = df_clean.copy()
    df["Attrition_Flag"] = (df["Attrition"] == "Yes").astype(int)
    df["Tenure_Band"] = pd.cut(df["Tenure_Years"], bins=[0, 1, 3, 5, 20], labels=["<1 Year", "1-3 Years", "3-5 Years", "5+ Years"], right=False)
    df["Salary_Band"] = pd.cut(df["Monthly_Income_INR"], bins=[0, 50000, 80000, 120000, 9999999], labels=["<50K", "50K-80K", "80K-1.2L", "1.2L+"])

    dept_agg = df.groupby("Department").agg(
        headcount=("Employee_ID", "count"),
        exits=("Attrition_Flag", "sum"),
        attrition_pct=("Attrition_Flag", lambda s: round(100 * s.mean(), 1)),
        avg_salary=("Monthly_Income_INR", "mean"),
    ).reset_index().sort_values("attrition_pct", ascending=False)

    tenure_agg = df.groupby("Tenure_Band", observed=False).agg(
        headcount=("Employee_ID", "count"),
        exits=("Attrition_Flag", "sum"),
        attrition_pct=("Attrition_Flag", lambda s: round(100 * s.mean(), 1)),
    ).reset_index()

    ot_agg = df.groupby("Overtime").agg(
        employees=("Employee_ID", "count"),
        exits=("Attrition_Flag", "sum"),
        attrition_pct=("Attrition_Flag", lambda s: round(100 * s.mean(), 1)),
    ).reset_index()

    sal_agg = df.groupby("Salary_Band", observed=False).agg(
        exits=("Attrition_Flag", "sum"),
        total=("Employee_ID", "count"),
        attrition_pct=("Attrition_Flag", lambda s: round(100 * s.mean(), 1)),
    ).reset_index()

    # PNG Preview
    sns.set_theme(style="whitegrid")
    fig, axes = plt.subplots(2, 2, figsize=(15, 10), dpi=160)
    fig.suptitle("HR Workforce Attrition & Compensation Analytics Dashboard", fontsize=15, fontweight="bold", color="#1B2A4A", y=0.98)

    ax1 = axes[0, 0]
    bars1 = ax1.barh(dept_agg["Department"], dept_agg["attrition_pct"], color="#1B2A4A")
    ax1.set_title("Attrition Rate (%) & Exit Count by Department", fontweight="bold")
    ax1.set_xlabel("Attrition Rate (%)")
    for b, r in zip(bars1, dept_agg.itertuples()):
        ax1.text(b.get_width() + 0.5, b.get_y() + b.get_height() / 2, f"{r.attrition_pct}% ({r.exits}/{r.headcount})", va="center", fontsize=8.5, fontweight="bold")
    ax1.set_xlim(0, dept_agg["attrition_pct"].max() * 1.32)

    ax2 = axes[0, 1]
    bars2 = ax2.bar(tenure_agg["Tenure_Band"].astype(str), tenure_agg["attrition_pct"], color="#3B82F6")
    ax2.set_title("Attrition Rate (%) by Tenure Band", fontweight="bold")
    ax2.set_ylabel("Attrition Rate (%)")
    for b, r in zip(bars2, tenure_agg.itertuples()):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.6, f"{r.attrition_pct}%", ha="center", fontweight="bold")
    ax2.set_ylim(0, tenure_agg["attrition_pct"].max() * 1.2)

    ax3 = axes[1, 0]
    bars3 = ax3.bar(ot_agg["Overtime"], ot_agg["attrition_pct"], color=["#10B981", "#EF4444"])
    ax3.set_title("Overtime Impact on Employee Attrition (%)", fontweight="bold")
    ax3.set_ylabel("Attrition Rate (%)")
    for b, r in zip(bars3, ot_agg.itertuples()):
        ax3.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.6, f"{r.attrition_pct}% ({r.exits} exits)", ha="center", fontweight="bold")
    ax3.set_ylim(0, ot_agg["attrition_pct"].max() * 1.2)

    ax4 = axes[1, 1]
    bars4 = ax4.bar(sal_agg["Salary_Band"].astype(str), sal_agg["attrition_pct"], color="#F59E0B")
    ax4.set_title("Attrition Rate (%) by Monthly Salary Band (INR)", fontweight="bold")
    ax4.set_ylabel("Attrition Rate (%)")
    for b, r in zip(bars4, sal_agg.itertuples()):
        ax4.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.5, f"{r.attrition_pct}%", ha="center", fontweight="bold")
    ax4.set_ylim(0, sal_agg["attrition_pct"].max() * 1.2)

    plt.tight_layout(rect=[0, 0, 1, 0.95])
    plt.savefig(OUT_DIR / "dashboard_preview.png", dpi=160)
    plt.close(fig)

    # Interactive HTML Dashboard (100% self-contained vanilla JS + SVG)
    records_json = df[["Department", "Location", "Job_Level", "Overtime", "Monthly_Income_INR", "Tenure_Years", "Job_Satisfaction", "Attrition_Flag"]].to_json(orient="records")
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>HR Workforce Attrition — Interactive Dashboard</title>
<style>
  body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 0; background: #f1f5f9; color: #1e293b; }}
  header {{ background: #1b2a4a; color: #fff; padding: 20px 32px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }}
  header h1 {{ margin: 0; font-size: 20px; }}
  header p {{ margin: 4px 0 0; font-size: 13px; color: #cbd5e1; }}
  .filters {{ display: flex; gap: 12px; flex-wrap: wrap; }}
  select {{ padding: 8px 12px; border-radius: 6px; border: 1px solid #94a3b8; font-size: 14px; font-weight: 600; }}
  main {{ max-width: 1200px; margin: 24px auto; padding: 0 20px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; margin-bottom: 24px; }}
  .card {{ background: #fff; border-radius: 10px; padding: 18px; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }}
  .card .lbl {{ font-size: 12px; font-weight: 700; color: #64748b; text-transform: uppercase; }}
  .card .val {{ font-size: 26px; font-weight: 700; color: #1b2a4a; margin-top: 6px; }}
  .grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(460px, 1fr)); gap: 20px; }}
  .bar-row {{ display: flex; align-items: center; margin: 10px 0; font-size: 13px; }}
  .bar-lbl {{ width: 130px; font-weight: 600; }}
  .bar-track {{ flex: 1; background: #e2e8f0; border-radius: 6px; height: 22px; overflow: hidden; margin: 0 10px; }}
  .bar-fill {{ height: 100%; background: #2563eb; border-radius: 6px; transition: width 0.25s; }}
  .bar-val {{ width: 110px; text-align: right; font-weight: 600; }}
</style>
</head>
<body>
<header>
  <div>
    <h1>HR Workforce Attrition &amp; Compensation Dashboard</h1>
    <p>Interactive Companion to Excel Workbook (1,470 Cleaned Employee Records)</p>
  </div>
  <div class="filters">
    <select id="deptFilter"><option value="All">Department: All</option><option>Engineering</option><option>Sales</option><option>Operations</option><option>Finance</option><option>Human Resources</option></select>
    <select id="locFilter"><option value="All">Location: All</option><option>Bengaluru</option><option>Gandhinagar</option><option>Mumbai</option></select>
    <select id="otFilter"><option value="All">Overtime: All</option><option value="Yes">Overtime: Yes</option><option value="No">Overtime: No</option></select>
  </div>
</header>
<main>
  <div class="kpis">
    <div class="card"><div class="lbl">Headcount</div><div class="val" id="kHead">-</div></div>
    <div class="card"><div class="lbl">Exits</div><div class="val" id="kExits">-</div></div>
    <div class="card"><div class="lbl">Attrition Rate</div><div class="val" id="kRate">-</div></div>
    <div class="card"><div class="lbl">Avg Monthly Salary</div><div class="val" id="kSal">-</div></div>
    <div class="card"><div class="lbl">Est. 6M Replacement Cost</div><div class="val" id="kCost">-</div></div>
  </div>
  <div class="grid">
    <div class="card"><h3>Attrition Rate by Department</h3><div id="deptChart"></div></div>
    <div class="card"><h3>Attrition Rate by Tenure Band</h3><div id="tenureChart"></div></div>
    <div class="card"><h3>Attrition Rate by Job Level</h3><div id="levelChart"></div></div>
    <div class="card"><h3>Attrition Rate by Job Satisfaction (1=Low, 4=High)</h3><div id="satChart"></div></div>
  </div>
</main>
<script>
const DATA = {records_json};
function renderBars(elId, rows, color) {{
  const el = document.getElementById(elId);
  el.innerHTML = rows.map(r => `
    <div class="bar-row">
      <div class="bar-lbl">${{r.label}}</div>
      <div class="bar-track"><div class="bar-fill" style="width:${{Math.min(100, r.rate*1.8)}}%;background:${{color}}"></div></div>
      <div class="bar-val">${{r.rate.toFixed(1)}}% (${{r.exits}}/${{r.total}})</div>
    </div>`).join("");
}}
function groupRate(arr, keyFn, order) {{
  const map = {{}};
  arr.forEach(d => {{
    const k = keyFn(d);
    if (!map[k]) map[k] = {{total:0, exits:0}};
    map[k].total++; map[k].exits += d.Attrition_Flag;
  }});
  const keys = order ? order.filter(k => map[k]) : Object.keys(map).sort((a,b) => (map[b].exits/map[b].total)-(map[a].exits/map[a].total));
  return keys.map(k => ({{label: k, total: map[k].total, exits: map[k].exits, rate: 100*map[k].exits/map[k].total}}));
}}
function update() {{
  const dept = document.getElementById("deptFilter").value;
  const loc = document.getElementById("locFilter").value;
  const ot = document.getElementById("otFilter").value;
  const sub = DATA.filter(d => (dept==="All"||d.Department===dept) && (loc==="All"||d.Location===loc) && (ot==="All"||d.Overtime===ot));
  const exits = sub.reduce((s,d) => s + d.Attrition_Flag, 0);
  const avgSal = sub.length ? sub.reduce((s,d) => s + d.Monthly_Income_INR, 0)/sub.length : 0;
  const cost = sub.filter(d => d.Attrition_Flag===1).reduce((s,d) => s + d.Monthly_Income_INR*6, 0);
  document.getElementById("kHead").textContent = sub.length.toLocaleString("en-IN");
  document.getElementById("kExits").textContent = exits.toLocaleString("en-IN");
  document.getElementById("kRate").textContent = sub.length ? (100*exits/sub.length).toFixed(1)+"%" : "0%";
  document.getElementById("kSal").textContent = "₹"+Math.round(avgSal).toLocaleString("en-IN");
  document.getElementById("kCost").textContent = "₹"+(cost/100000).toFixed(1)+"L";
  renderBars("deptChart", groupRate(sub, d => d.Department), "#1b2a4a");
  renderBars("tenureChart", groupRate(sub, d => d.Tenure_Years<1?"<1 Year":d.Tenure_Years<=3?"1-3 Years":d.Tenure_Years<=5?"3-5 Years":"5+ Years", ["<1 Year","1-3 Years","3-5 Years","5+ Years"]), "#2563eb");
  renderBars("levelChart", groupRate(sub, d => d.Job_Level, ["Junior","Mid-Level","Senior","Lead"]), "#059669");
  renderBars("satChart", groupRate(sub, d => "Rating "+d.Job_Satisfaction, ["Rating 1","Rating 2","Rating 3","Rating 4"]), "#d97706");
}}
["deptFilter","locFilter","otFilter"].forEach(id => document.getElementById(id).addEventListener("change", update));
update();
</script>
</body>
</html>"""
    (OUT_DIR / "dashboard.html").write_text(html, encoding="utf-8")

    total_cost_inr = int((df[df["Attrition_Flag"] == 1]["Monthly_Income_INR"] * 6).sum())
    ot_yes = float(ot_agg[ot_agg["Overtime"] == "Yes"]["attrition_pct"].iloc[0])
    ot_no = float(ot_agg[ot_agg["Overtime"] == "No"]["attrition_pct"].iloc[0])

    metrics = {
        "audit": audit,
        "overall": {
            "clean_employees": int(len(df)),
            "exits": int(df["Attrition_Flag"].sum()),
            "overall_attrition_pct": round(float(100 * df["Attrition_Flag"].mean()), 1),
            "avg_monthly_salary_inr": round(float(df["Monthly_Income_INR"].mean()), 0),
            "estimated_6m_replacement_cost_inr": total_cost_inr,
        },
        "highest_attrition_dept": {
            "department": str(dept_agg.iloc[0]["Department"]),
            "attrition_pct": float(dept_agg.iloc[0]["attrition_pct"]),
            "exits": int(dept_agg.iloc[0]["exits"]),
        },
        "lowest_attrition_dept": {
            "department": str(dept_agg.iloc[-1]["Department"]),
            "attrition_pct": float(dept_agg.iloc[-1]["attrition_pct"]),
        },
        "overtime_impact": {
            "overtime_yes_attrition_pct": ot_yes,
            "overtime_no_attrition_pct": ot_no,
            "risk_multiplier": round(ot_yes / ot_no, 2),
        },
        "under_1yr_attrition_pct": float(tenure_agg.iloc[0]["attrition_pct"]),
    }
    (OUT_DIR / "summary_metrics.json").write_text(json.dumps(metrics, indent=2), encoding="utf-8")
    return metrics


def main() -> None:
    df_raw = generate_raw_hr_data()
    df_clean, audit = clean_hr_data(df_raw)
    out_xlsx = build_excel_workbook(df_raw, df_clean, audit)
    metrics = build_outputs_and_interactive_html(df_clean, audit)
    print(f"Workbook saved: {out_xlsx}")
    print(json.dumps(metrics, indent=2))


if __name__ == "__main__":
    main()
